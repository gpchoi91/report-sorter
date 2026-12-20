/* API 서버 시험: node api/test/run.mjs */
import { test } from 'node:test';
import { isSeoulTime, useSeoulTime } from '../src/tz';
import * as assert from 'node:assert/strict';
import { mkdtempSync } from 'fs';
import { tmpdir } from 'os';
import { join } from 'path';
import { AddressInfo } from 'net';
import { createHmac } from 'crypto';
import { hashKey, newApiKey, newTokenKey, roleOfKey, seal, tokenKeyFrom, unseal } from '../src/secret';
import { BlobStore, DirStore, parseConnectionString, sharedKeySignature, storeError } from '../src/blob';
import { KeyBook, OLD_CONNECTOR_BEFORE, TOUCH_EVERY_MS, isOldConnectorKey, keyClock, keyExpired, keyExpiresAt, keyLastDay, schoolYearAt } from '../src/keys';

// 키 만료(학년도 끝)를 볼 때는 2026학년도 안의 한 날로 고정: 시험을 돌리는 날이 바뀌어도 예전 날짜로 만든 시험용 키가 끝나지 않게
keyClock.now = () => Date.UTC(2026, 11, 17, 3, 0);
import { API_VERSION, Limiter, clientIp, createServer } from '../src/server';
import { createHash } from 'crypto';
import { OPS, TEACHER_KEY_OPS, WRITES_CLOSED, COURSE_SHARED_MSG, apiActivity, courseScope, publicOps, choiceArgs, opAllowed, findOp, decodeFiles, formalNameHas, parseClass, pickHomeroom, pickStudents, reportMatrix, gridRows, UPLOAD_BODY_MAX, rosterFromLog, writableYears, checkWritableYear, ITEM_ID_RE, uploadChecks } from '../src/ops';
import { OLD_CONNECTOR_KEYS, OLD_CONNECTOR_MINE, OLD_CONNECTOR_NAME, connectHtml, guideText, keyName, keysHtml, setupDoneHtml, setupHtml } from '../src/pages';
import { LOOKUP_LANES, classRoster } from '../src/classRoster';
import type { ILogRow } from '../../src/webparts/reportSorter/services/activities';
import { MCP_INSTRUCTIONS, toolsOf } from '../src/mcp';
import { FORBIDDEN_FIELDS, FORBIDDEN_OPS, POLICY_OPS, PRIVACY_POLICY_DATE, PRIVACY_POLICY_DOC, STUDENT_SAFE_FIELDS, peopleOf, policyAllows, privacyGuard } from '../src/privacyPolicy';
import { existsSync, readFileSync } from 'fs';
import { API_GRAPH_LIMITS, DATA_ERROR_TTL_MS, GENERIC_ERROR, READ_LATE_MSG, SETTINGS_CHECK_MS, buildCtx, dataTtl, deadlineTokens, featureOpen, forgetAppData, ICtx, needRoster, publicError, settingsMark, withOpDeadline } from '../src/context';
import {
  BASE_GRAPH_SCOPES,
  CHANNEL_ADMIN_TEXT,
  CHANNEL_CONSENT_NOTICE,
  CHANNEL_CONSENT_NOTICE_TEAMS,
  CHANNEL_DECLINED_TEXT,
  CHANNEL_GRAPH_SCOPES,
  CHANNEL_STOPPED_TEXT,
  GRAPH_SCOPES,
  MsalTokenProvider,
  SCOPE_DECLINED_TEXT,
  authErrorText,
  channelAdminText,
  channelStoppedText,
  isDeclined,
  scopePopupBlockedText
} from '../../web/auth';
import type { IAppConfig, IAppData } from '../../src/webparts/reportSorter/services/config';
import { isoDate, isoMonth } from '../../src/webparts/reportSorter/services/dates';
import { currentSchoolYear } from '../../src/webparts/reportSorter/services/classify';
import { bookableError, isPastSlot } from '../../src/webparts/reportSorter/services/rooms';
import type { IStore } from '../src/blob';

const tk = (): Buffer => tokenKeyFrom(newTokenKey()) as Buffer;
const store = (): DirStore => new DirStore(mkdtempSync(join(tmpdir(), 'rsapi-')));

test('키 모양과 종류', () => {
  const a = newApiKey('admin');
  const t = newApiKey('teacher');
  assert.match(a, /^rsa_[A-Za-z0-9_-]{43}$/);
  assert.match(t, /^rst_[A-Za-z0-9_-]{43}$/);
  assert.equal(roleOfKey(a), 'admin');
  assert.equal(roleOfKey(t), 'teacher');
  assert.equal(roleOfKey('rsx_' + 'a'.repeat(43)), undefined);
  assert.equal(roleOfKey(t + 'x'), undefined);
  assert.notEqual(hashKey(a), hashKey(t));
});

test('토큰 암호화: 되돌리기, 다른 키로는 실패, 고치면 실패', () => {
  const k = tk();
  const s = seal('refresh-token-값', k);
  assert.ok(!s.includes('refresh'));
  assert.equal(unseal(s, k), 'refresh-token-값');
  assert.throws(() => unseal(s, tk()));
  const parts = s.split('.');
  parts[3] = parts[3].slice(0, -2) + (parts[3].endsWith('AA') ? 'BB' : 'AA');
  assert.throws(() => unseal(parts.join('.'), k));
  assert.equal(tokenKeyFrom('짧음'), undefined);
});

test('키 장부: 만들기·찾기·종류 확인·지우기', async () => {
  const st = store();
  const book = new KeyBook(st, tk());
  const { key, info } = await book.create({ role: 'teacher', email: 't1@x', name: '선생님1', refreshToken: 'rt1' });
  const raw = JSON.stringify(await book.list());
  assert.ok(!raw.includes(key), '원문 키는 저장하지 않음');
  const f = await book.find(key);
  assert.ok(f);
  assert.equal(f.refreshToken, 'rt1');
  assert.equal(f.record.email, 't1@x');
  // 같은 몸통에 앞머리만 바꾼 키(관리자용인 척)는 안 통함
  assert.equal(await book.find('rsa_' + key.slice(4)), undefined);
  assert.equal(await book.rotate(f.hash, 'rt2'), true);
  assert.equal((await book.find(key))!.refreshToken, 'rt2');
  assert.ok(await book.revoke(info.id));
  assert.equal(await book.find(key), undefined);
  assert.equal((await book.list()).length, 0);
});

test('DirStore는 폴더 밖 이름을 거부', async () => {
  const st = store();
  await assert.rejects(st.put('../x.json', '1'));
  assert.equal(await st.get('a/../../x'), undefined);
});

test('Blob 공유 키 서명: 문서의 문자열 모양', () => {
  const key = Buffer.from('secret-key').toString('base64');
  const headers = { 'x-ms-date': 'Sun, 13 Dec 2026 05:00:00 GMT', 'x-ms-version': '2023-11-03', 'x-ms-blob-type': 'BlockBlob', 'content-type': 'application/json' };
  const sig = sharedKeySignature('acct', key, 'PUT', '/rs-api/keys/a.json', headers, 12);
  const expected = [
    'PUT', '', '', '12', '', 'application/json', '', '', '', '', '', '',
    'x-ms-blob-type:BlockBlob\nx-ms-date:Sun, 13 Dec 2026 05:00:00 GMT\nx-ms-version:2023-11-03',
    '/acct/rs-api/keys/a.json'
  ].join('\n');
  assert.equal(sig, createHmac('sha256', Buffer.from(key, 'base64')).update(expected).digest('base64'));
  assert.deepEqual(parseConnectionString('DefaultEndpointsProtocol=https;AccountName=ab;AccountKey=Zm9v;EndpointSuffix=core.windows.net'), { account: 'ab', key: 'Zm9v', suffix: 'core.windows.net' });
});

function fakeCtx(keyRole: 'admin' | 'teacher', admin: boolean, features: Record<string, { mode: string }> = {}): ICtx {
  return {
    keyRole,
    access: { admin, classChange: false, duty: false, m365: false, training: false, myClasses: [], myHomerooms: [] },
    data: { settings: { features } }
  } as unknown as ICtx;
}

test('권한: 선생님용 키는 관리자 작업 불가, 관리자용 키도 앱 관리자일 때만', () => {
  const adminOps = OPS.filter((o) => o.level !== 'teacher');
  assert.ok(adminOps.length > 0);
  for (const op of adminOps) {
    assert.equal(opAllowed(fakeCtx('teacher', true), op).ok, false, `${op.name}: 선생님 키 + 관리자 계정`);
    assert.equal(opAllowed(fakeCtx('admin', false), op).ok, false, `${op.name}: 관리자 키 + 일반 계정`);
    assert.equal(opAllowed(fakeCtx('admin', true), op).ok, true, `${op.name}: 관리자 키 + 관리자 계정`);
  }
  const meals = findOp('meals')!;
  assert.equal(opAllowed(fakeCtx('teacher', false), meals).ok, true);
});

test('권한: 앱에서 안 열린 기능은 API로도 안 열림', () => {
  // 읽기 작업 모양(쓰기는 2026-12-17부터 모두 닫힘).
  // 지침 허용 목록에 있는 읽기 작업 이름으로 기능 판정만 본다(지침에 없는 이름은 2026-12-17부터 키 종류와 상관없이 막힘)
  const chatRead = { name: 'teachers', summary: '', level: 'teacher' as const, feature: 'chat', run: async () => 1 };
  const ctx = fakeCtx('admin', false, { chat: { mode: 'admin' } });
  assert.equal(featureOpen(ctx, 'chat'), false);
  // 닫힌 기능 오류는 내부 key가 아니라 한국어 이름으로 알린다
  const closed = opAllowed(ctx, chatRead);
  assert.ok(!closed.ok && closed.why.includes("'채팅 보내기' 기능이 열려 있지 않습니다"), JSON.stringify(closed));
  assert.ok(!closed.ok && !closed.why.includes("'chat'"));
  // 기본값이 관리자만인 기능(특별실): 읽기 작업 room-week
  assert.equal(opAllowed(fakeCtx('teacher', false), findOp('room-week')!).ok, false);
  assert.equal(opAllowed(fakeCtx('teacher', false, { rooms: { mode: 'all' } }), findOp('room-week')!).ok, true);
  // 관리자는 다 열림
  assert.equal(opAllowed(fakeCtx('admin', true, { chat: { mode: 'admin' } }), chatRead).ok, true);
});

test('개인정보 줄이기(2026-12-17): 학생 찾기·채팅 읽기·비밀번호 바꾸기는 없고, 쓰기 작업은 키 종류와 상관없이 닫힘', () => {
  for (const n of ['students', 'chats-recent', 'chat-messages', 'class-password-reset']) assert.equal(findOp(n), undefined, n);
  // 관리자 요청으로 뺌: 세특 부탁(전출·전학 여부)·회람(본문)
  for (const n of ['class-setuk-asks', 'class-setuk-ask-delete', 'setuk-asks-mine', 'setuk-ask-done', 'circulars', 'circular-confirm']) {
    assert.equal(findOp(n), undefined, n);
    assert.ok(TEACHER_KEY_OPS.indexOf(n) < 0, n);
    assert.doesNotMatch(guideText('https://x'), new RegExp(`- ${n}:`), n);
  }
  assert.ok(!toolsOf(OPS as never).some((t) => /setuk|circular/.test(String(t.name))), '커넥터 도구에도 없음');
  const all = { chat: { mode: 'all' }, rooms: { mode: 'all' }, upload: { mode: 'all' }, training: { mode: 'all' }, myclass: { mode: 'all' }, circular: { mode: 'all' }, poll: { mode: 'all' } };
  const writes = OPS.filter((o) => o.write && o.name.indexOf('admin-') !== 0);
  assert.ok(writes.length >= 6, String(writes.length));
  for (const op of writes) {
    for (const ctx of [fakeCtx('teacher', true, all), fakeCtx('admin', true, all)]) {
      const r = opAllowed(ctx, op);
      assert.equal(r.ok, false, op.name);
      assert.ok(!r.ok && r.status === 403 && /쓰기 작업/.test(r.why), op.name);
    }
    assert.ok(TEACHER_KEY_OPS.indexOf(op.name) < 0, `${op.name}: 선생님용 키 허용 목록에서 뺌`);
  }
  // 키 관리 작업만 예외(관리자용 키 + 앱 관리자)
  assert.equal(opAllowed(fakeCtx('admin', true), findOp('admin-key-revoke')!).ok, true);
  // 키 없이 보이는 안내·형식에는 열린 읽기 작업만
  const g = guideText('https://x');
  for (const n of ['send-chat', 'room-book', 'report-upload', 'students', 'chat-messages', 'class-password-reset', 'admin-keys']) assert.doesNotMatch(g, new RegExp(`- ${n}:`), n);
  assert.match(g, /- meals:/);
});

test('권한: 학적 변경·M365·관리 기능은 선생님용 키로 막힘(관리자 계정이어도)', () => {
  const fake = { name: 'my-class', summary: '', level: 'teacher' as const, feature: 'enrollment', run: async () => 1 };
  assert.equal(opAllowed(fakeCtx('teacher', true, { enrollment: { mode: 'all' } }), fake).ok, false);
  assert.equal(opAllowed(fakeCtx('admin', true), fake).ok, true);
  for (const f of ['m365', 'admin']) assert.equal(opAllowed(fakeCtx('teacher', true), { ...fake, feature: f }).ok, false, f);
  assert.ok(!OPS.some((o) => o.feature === 'enrollment' && o.level === 'teacher' && opAllowed(fakeCtx('teacher', true), o).ok));
});

test('새 작업은 지침 허용 목록에 넣기 전에는 어느 키로도 안 열리고, 넣은 뒤에도 기본은 관리자용 키 전용(선생님용은 허용 목록만)', () => {
  const fresh = { name: 'brand-new', summary: '', level: 'teacher' as const, run: async () => 1 };
  assert.equal(opAllowed(fakeCtx('teacher', true), fresh).ok, false);
  const r = opAllowed(fakeCtx('admin', true), fresh);
  assert.ok(!r.ok && r.status === 403 && /개인정보 지침에 없는 작업/.test(r.why), JSON.stringify(r));
  // 지침에는 있지만 선생님용 키 허용 목록에 없는 읽기 작업 모양: 관리자용 키로만
  const listed = { ...fresh, name: 'admin-reload' };
  assert.equal(opAllowed(fakeCtx('teacher', true), listed).ok, false);
  assert.equal(opAllowed(fakeCtx('admin', false), listed).ok, true);
  for (const n of TEACHER_KEY_OPS) {
    const op = findOp(n);
    assert.ok(op, `허용 목록의 '${n}' 작업이 없음`);
    assert.equal(op.level, 'teacher', `${n}: 관리자 작업은 허용 목록에 넣지 않음`);
  }
  for (const op of OPS) if (TEACHER_KEY_OPS.indexOf(op.name) < 0) assert.equal(opAllowed(fakeCtx('teacher', true), op).ok, false, op.name);
});

test('작업 이름이 겹치지 않고, 쓰기 작업은 표시됨', () => {
  const names = OPS.map((o) => o.name);
  assert.equal(new Set(names).size, names.length);
  for (const n of ['send-chat', 'poll-vote', 'room-book', 'room-cancel', 'admin-key-revoke']) assert.equal(findOp(n)!.write, true, n);
});

test('학생 사진은 API 작업·MCP 도구로 열지 않음', () => {
  const text = JSON.stringify(OPS) + JSON.stringify(toolsOf(OPS as never));
  assert.doesNotMatch(text, /사진|photo|thumbnail/i);
});

async function withServer(fn: (base: string, calls: { op: string; args: unknown }[]) => Promise<void>, kind: 'admin' | 'teacher' = 'teacher', reject?: string): Promise<void> {
  const st = store();
  const calls: { op: string; args: unknown }[] = [];
  const srv = createServer({
    store: st,
    tokenKey: tk(),
    auth: { tenantId: 't', clientId: 'c' },
    hooks: {
      redeemCode: async (_c, code, redirectUri, verifier) => {
        assert.equal(code, 'CODE');
        assert.match(redirectUri, /\/setup\/callback$/);
        assert.ok(verifier.length >= 43);
        return { access_token: 'x.e30.y', refresh_token: 'rt', expires_in: 3600 };
      },
      checkCreator: async () => {
        if (reject) throw Object.assign(new Error(reject), { status: 403 });
        return { email: 'me@x', name: '나', admin: kind === 'admin' };
      },
      runOp: async (rec, _h, op, args) => {
        calls.push({ op, args });
        if (op === 'ops')
          return [
            { name: 'meals', summary: '급식', write: false, params: { date: { type: 'string', desc: '날짜' } } },
            { name: 'send-chat', summary: '채팅 보내기', write: true, params: { to: { type: 'array', items: 'string', desc: '받는 분', required: true }, text: { type: 'string', desc: '글', required: true } } }
          ];
        if (op === 'school-events') throw Object.assign(new Error('이 선생님에게는 열려 있지 않습니다.'), { status: 403 });
        return { role: rec.role, op };
      }
    }
  });
  await new Promise<void>((r) => srv.listen(0, '127.0.0.1', r));
  const base = `http://127.0.0.1:${(srv.address() as AddressInfo).port}`;
  try {
    await fn(base, calls);
  } finally {
    srv.close();
  }
}

const j = async (r: Promise<Response>): Promise<{ status: number; body: Record<string, unknown>; headers: Headers }> => {
  const x = await r;
  return { status: x.status, body: (await x.json()) as Record<string, unknown>, headers: x.headers };
};
const post = (u: string, b: unknown, key?: string): Promise<Response> =>
  fetch(u, { method: 'POST', headers: { 'Content-Type': 'application/json', ...(key ? { Authorization: `Bearer ${key}` } : {}) }, body: JSON.stringify(b) });

/** 브라우저 로그인으로 키 받기(돌아오는 화면에 나온 키). 키가 없으면 화면 상태와 글 */
async function browserLogin(base: string, body: Record<string, unknown> = { label: '피클' }): Promise<{ status: number; key?: string; html: string }> {
  const s = await j(post(`${base}/setup/start`, body));
  assert.equal(s.status, 200);
  const r = await fetch(`${base}/setup/callback?code=CODE&state=${s.body.flowId}`);
  const html = await r.text();
  const m = /K="(rs[at]_[A-Za-z0-9_-]{43})"/.exec(html);
  return { status: r.status, key: m ? m[1] : undefined, html };
}

test('키 만들기 흐름과 키로 부르기', async () => {
  await withServer(async (base, calls) => {
    const key = String((await browserLogin(base, { kind: 'teacher', label: '피클' })).key);
    assert.match(key, /^rst_/);

    assert.equal((await j(fetch(`${base}/v1/ops`))).status, 401);
    assert.equal((await j(fetch(`${base}/v1/ops`, { headers: { Authorization: 'Bearer rst_' + 'A'.repeat(43) } }))).status, 401);
    const list = await j(fetch(`${base}/v1/ops`, { headers: { Authorization: `Bearer ${key}` } }));
    assert.equal(list.status, 200);
    const m = await j(fetch(`${base}/v1/ops/meals?date=2026-12-14`, { headers: { 'X-API-Key': key } }));
    assert.deepEqual(m.body.result, { role: 'teacher', op: 'meals' });
    // 쓰기 작업은 GET으로 안 됨
    assert.equal((await j(fetch(`${base}/v1/ops/send-chat?to=a&text=b`, { headers: { Authorization: `Bearer ${key}` } }))).status, 405);
    const sc = await j(post(`${base}/v1/ops/send-chat`, { to: ['a@x'], text: '안녕' }, key));
    assert.equal(sc.status, 200);
    assert.deepEqual(calls.map((c) => c.op), ['ops', 'meals', 'send-chat']);
    assert.deepEqual(calls[2].args, { to: ['a@x'], text: '안녕' });
    // 이 키 지우기
    assert.equal((await j(fetch(`${base}/v1/key`, { method: 'DELETE', headers: { Authorization: `Bearer ${key}` } }))).status, 200);
    assert.equal((await j(fetch(`${base}/v1/ops`, { headers: { Authorization: `Bearer ${key}` } }))).status, 401);
  });
});

test('일반 선생님은 관리자용 키를 달라고 해도 선생님용만 받음', async () => {
  await withServer(async (base) => {
    const p = await browserLogin(base, { kind: 'admin' });
    assert.match(String(p.key), /^rst_/);
    assert.match(p.html, /C=""/);
    // 고르기 단계는 관리자만 받는 id가 있어야 함
    const c = await j(post(`${base}/setup/choose`, { pendingId: 'AAAAAAAAAAAAAAAAAAAAAA', kind: 'admin' }));
    assert.equal(c.status, 404);
    assert.equal(c.body.key, undefined);
  });
});

test('명단에 없으면 키를 못 만듦', async () => {
  await withServer(
    async (base) => {
      const p = await browserLogin(base);
      assert.ok(p.status >= 400, String(p.status));
      assert.match(p.html, /명단에 있는 계정만/);
      assert.equal(p.key, undefined);
      assert.doesNotMatch(p.html, /rs[at]_[A-Za-z0-9_-]{43}/);
    },
    'teacher',
    '앱 선생님 명단에 있는 계정만 키를 만들 수 있습니다.'
  );
});

test('앱 관리자는 로그인한 뒤 키 종류를 고름', async () => {
  await withServer(async (base) => {
    const s = await j(post(`${base}/setup/start`, { label: '피클' }));
    const r = await fetch(`${base}/setup/callback?code=CODE&state=${s.body.flowId}`);
    const html = await r.text();
    assert.doesNotMatch(html, /rs[at]_[A-Za-z0-9_-]{43}/);
    const m = /C="([A-Za-z0-9_-]+)"/.exec(html);
    assert.ok(m, '고르기 id가 있어야 함');
    const c = await j(post(`${base}/setup/choose`, { pendingId: m![1], kind: 'admin' }));
    assert.match(String(c.body.key), /^rsa_/);
    // 한 번만
    assert.equal((await j(post(`${base}/setup/choose`, { pendingId: m![1], kind: 'admin' }))).status, 404);
  }, 'admin');
});

test('브라우저 로그인(PKCE)으로 키 만들기', async () => {
  await withServer(async (base) => {
    const s = await j(post(`${base}/setup/start`, { kind: 'teacher', label: '피클' }));
    assert.equal(s.status, 200);
    const u = new URL(String(s.body.authorizeUrl));
    assert.equal(u.host, 'login.microsoftonline.com');
    assert.equal(u.searchParams.get('code_challenge_method'), 'S256');
    assert.equal(u.searchParams.get('state'), s.body.flowId);
    assert.match(String(u.searchParams.get('redirect_uri')), /^https:\/\/127\.0\.0\.1:\d+\/setup\/callback$/);
    const redirect = `${base}/setup/callback`;
    const r = await fetch(`${redirect}?code=CODE&state=${s.body.flowId}`);
    assert.equal(r.status, 200);
    const html = await r.text();
    assert.match(html, /rst_[A-Za-z0-9_-]{43}/);
    // 같은 state로 다시 오면 키 없음
    const again = await fetch(`${redirect}?code=CODE&state=${s.body.flowId}`);
    assert.equal(again.status, 404);
    assert.doesNotMatch(await again.text(), /rst_/);
    // 로그인 오류는 글자 그대로 보여 주지 않고 이스케이프
    const s2 = await j(post(`${base}/setup/start`, { kind: 'teacher' }));
    const bad = await fetch(`${base}/setup/callback?state=${s2.body.flowId}&error=access_denied&error_description=${encodeURIComponent('AADSTS53003: <b>x</b>')}`);
    assert.equal(bad.status, 400);
    const bt = await bad.text();
    assert.match(bt, /AADSTS53003: &lt;b&gt;/);
  });
});

test('잘못된 본문과 없는 주소'
, async () => {
  await withServer(async (base) => {
    const r = await fetch(`${base}/setup/start`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '[1,2' });
    assert.equal(r.status, 400);
    assert.equal((await fetch(`${base}/zzz`)).status, 404);
    const g = await fetch(`${base}/guide`);
    const gt = await g.text();
    assert.match(gt, /school-events/);
    assert.doesNotMatch(gt, /send-chat:/);
    const o = (await (await fetch(`${base}/openapi.json`)).json()) as { paths: Record<string, unknown> };
    assert.ok(o.paths['/v1/ops/meals']);
    assert.equal(o.paths['/v1/ops/send-chat'], undefined);
    assert.equal(o.paths['/v1/ops/admin-keys'], undefined);
  });
});

test('피클용 선생님 기능: 우리 반 보고서·비밀번호, 수업·분반, 보고서 올리기, 연수증', () => {
  const want: [string, string, boolean][] = [
    ['my-class', 'myclass', false],
    ['class-reports', 'myclass', false],
    ['courses', 'lookup', false],
    ['report-upload', 'upload', true],
    ['training-submit', 'training', true]
  ];
  for (const [name, feature, write] of want) {
    const op = findOp(name)!;
    assert.ok(op, name);
    assert.equal(op.level, 'teacher', name);
    assert.equal(op.feature, feature, name);
    assert.equal(!!op.write, write, name);
    // 쓰기(올리기·연수증)는 2026-12-17부터 선생님용 키 허용 목록에서 뺌(쓰기 작업 닫힘)
    assert.equal(TEACHER_KEY_OPS.indexOf(name) >= 0, !write, `${name}: 선생님용 키 허용 목록`);
  }
  // 비밀번호 바꾸기는 API에서 아예 뺌(2026-12-17)
  assert.equal(findOp('class-password-reset'), undefined);
  const open = { myclass: { mode: 'all' } };
  assert.ok(findOp('report-upload')!.maxBody! > 256 * 1024);
  // 기능이 앱에서 안 열려 있으면 선생님 키로도 안 됨(우리 반·연수는 기본이 관리자만)
  assert.equal(opAllowed(fakeCtx('teacher', false), findOp('class-reports')!).ok, false);
  // 검토 13회차 N2: 우리 반이 숨김·관리자만이면 담임 반 명단(MS·센스쿨 계정)도 선생님 키로 못 읽음
  const hidden = { myclass: { mode: 'admin', hide: true } } as unknown as Record<string, { mode: string }>;
  const homeroom = (keyRole: 'admin' | 'teacher', admin: boolean, f: Record<string, { mode: string }>): ICtx => {
    const c = fakeCtx(keyRole, admin, f) as unknown as { access: { myClasses: string[] } };
    c.access.myClasses = ['1-3'];
    return c as unknown as ICtx;
  };
  assert.equal(opAllowed(homeroom('teacher', false, {}), findOp('my-class')!).ok, false);
  assert.equal(opAllowed(homeroom('teacher', false, hidden), findOp('my-class')!).ok, false);
  assert.equal(opAllowed(homeroom('teacher', false, open), findOp('my-class')!).ok, true);
  assert.equal(opAllowed(fakeCtx('teacher', false), findOp('training-submit')!).ok, false);
  assert.equal(opAllowed(fakeCtx('teacher', false), findOp('courses')!).ok, true);
  assert.equal(opAllowed(fakeCtx('teacher', false), findOp('report-upload')!).ok, false, '쓰기 작업 닫힘');
});

test('담임 반 고르기: 내 반만, 둘이면 물어봄', () => {
  assert.deepEqual(parseClass('2-3'), { grade: 2, cls: 3 });
  assert.deepEqual(parseClass('2학년 3반'), { grade: 2, cls: 3 });
  assert.deepEqual(parseClass('203'), { grade: 2, cls: 3 });
  assert.equal(parseClass('반'), undefined);
  const hr = (g: number, c: number) => ({ grade: g, cls: c, teacherName: 't' }) as never;
  const ctx = (mine: unknown[]) => ({ access: { myHomerooms: mine }, data: { homerooms: [hr(1, 1), hr(2, 3), hr(3, 5)] } }) as never;
  assert.equal(pickHomeroom(ctx([hr(2, 3)]), '').cls, 3);
  assert.throws(() => pickHomeroom(ctx([]), ''), /담임 반이 없습니다/);
  assert.throws(() => pickHomeroom(ctx([hr(2, 3), hr(3, 5)]), ''), /둘 이상/);
  assert.equal(pickHomeroom(ctx([hr(2, 3), hr(3, 5)]), '3-5').grade, 3);
  assert.throws(() => pickHomeroom(ctx([hr(2, 3)]), '1-1'), /담임 반이 아닙니다/);
  // 관리자(관리자용 키)만 다른 반 보고서 보기
  assert.equal(pickHomeroom(ctx([hr(2, 3)]), '1-1', true).grade, 1);
});

test('우리 반 보고서 셈: 낸·안 낸·활동만 한 학생, 띄어쓰기 다른 활동명은 하나', () => {
  const st = (num: number, name: string) => ({ grade: 2, cls: 3, num, name });
  const roster = [st(2, '나'), st(1, '가'), st(3, '다')];
  const row = (id: string, activity: string, status = '', fileName = 'a.hwp') => ({ studentId: id, name: '', activity, when: '', teacher: '김선생', fileName, url: '', description: '', areas: '', remark: '', status });
  const m = reportMatrix(roster, [
    row('20301', '독서 토론'),
    row('20302', '독서토론', '미제출(활동 참여)', ''),
    row('20399', '독서 토론'),
    row('20303', '진로', '나중에 제출함')
  ]);
  assert.equal(m.students, 3);
  assert.equal(m.activities.length, 1, '취소·나중에 제출만 있는 활동은 빠짐');
  const a = m.activities[0];
  assert.equal(a.name, '독서 토론');
  assert.equal(a.done, 1);
  assert.deepEqual(a.submitted, [{ num: 1, name: '가' }]);
  assert.deepEqual(a.notSubmitted, [{ num: 2, name: '나' }], '미제출 표시 = 활동은 했지만 안 냄');
  assert.deepEqual(a.noRecord, [{ num: 3, name: '다' }], '기록 없음은 미제출과 따로');
  assert.deepEqual(a.files, [{ name: 'a.hwp', students: [1] }], '명단 밖 학번 파일은 학생 번호 없이 한 번만');
  assert.equal(m.notInRoster, 1);
});

test('반 하나에 여러 학생이 든 파일은 한 번만, 학생 번호를 모아서', () => {
  const st = (num: number) => ({ grade: 1, cls: 4, num, name: `s${num}` });
  const row = (id: string) => ({ studentId: id, name: '', activity: '멘티', when: '2026-12-09 08:44', teacher: '', fileName: 'all_104.xlsx', url: 'https://x/all', description: '', areas: '', remark: '', status: '' });
  const m = reportMatrix([st(1), st(2), st(3)], [row('10403'), row('10401')]);
  assert.deepEqual(m.activities[0].files, [{ name: 'all_104.xlsx', url: 'https://x/all', students: [1, 3], when: '2026-12-09 08:44' }]);
  assert.equal(m.activities[0].done, 2);
});

test('반 시간표는 1-4·104·1학년 4반 모두 같은 반', () => {
  const g = { sheet: 's', title: 't', kind: 'class', periods: 7, rows: [{ name: '1학년 4반', slots: [] }, { name: '1학년 14반', slots: [] }] } as never;
  for (const n of ['1-4', '104', '1학년 4반', '1학년4반', '1-4반']) assert.equal(gridRows(g, n, true).length, 1, n);
  assert.equal(gridRows(g, '1-14', true).length, 1);
  assert.equal(gridRows(g, '1-4').length, 0, '선생님 시간표에는 반 맞추기 안 함');
});

test('비밀번호 바꿀 학생 고르기', () => {
  const st = (num: number, name: string) => ({ grade: 2, cls: 3, num, name, email: `s${num}@x` });
  const roster = [st(1, '김가람'), st(2, '이나래'), st(3, '김가온')];
  assert.equal(pickStudents(roster, ['전체']).length, 3);
  assert.deepEqual(pickStudents(roster, ['2', '20303', '2번']).map((s) => s.num), [2, 3]);
  assert.deepEqual(pickStudents(roster, ['이나래']).map((s) => s.num), [2]);
  assert.throws(() => pickStudents(roster, ['김가']), /여러 학생/);
  assert.throws(() => pickStudents(roster, ['박하늘']), /찾지 못한/);
  assert.throws(() => pickStudents(roster, ['20401']), /찾지 못한/, '다른 반 학번은 안 됨');
  assert.throws(() => pickStudents(roster, []), /students/);
});

test('파일 받기(base64): 머리 떼기, 경로 정리, 크기·개수 한도', () => {
  const b = Buffer.from('안녕').toString('base64');
  const f = decodeFiles({ files: [{ name: '../1학년 4반//가.hwp', base64: `data:application/octet-stream;base64,${b}` }] });
  assert.equal(f[0].name, '가.hwp');
  assert.equal(f[0].path, '1학년 4반/가.hwp');
  assert.equal(Buffer.from(f[0].data).toString(), '안녕');
  assert.throws(() => decodeFiles({}), /files/);
  assert.throws(() => decodeFiles({ files: [{ name: 'a', base64: '!!' }] }), /base64/);
  assert.throws(() => decodeFiles({ files: [{ name: 'a', base64: Buffer.alloc(11).toString('base64') }] }, 'files', { file: 10, total: 100, count: 5 }), /MB까지/);
  assert.throws(() => decodeFiles({ files: [1, 2, 3].map((i) => ({ name: `${i}`, base64: b })) }, 'files', { file: 100, total: 100, count: 2 }), /2개까지/);
});

test('서버: 비밀번호는 주소에 못 넣음, 파일 받는 작업만 큰 본문 허용', async () => {
  await withServer(async (base, calls) => {
    const key = String((await browserLogin(base)).key);
    // 비밀번호 바꾸기 작업은 API에서 뺌(2026-12-17)
    assert.equal(findOp('class-password-reset'), undefined);
    assert.equal(calls.length, 0);
    const big = 'A'.repeat(400 * 1024);
    assert.equal((await j(post(`${base}/v1/ops/send-chat`, { to: ['a@x'], text: big }, key))).status, 413);
    assert.equal((await j(post(`${base}/v1/ops/report-upload`, { activity: 'x', files: [{ name: 'a.hwp', base64: big }] }, key))).status, 200);
    assert.ok(UPLOAD_BODY_MAX > 400 * 1024);
  });
});

test('우리 반 수강·선생님 등: 선생님용 키에도 엶(2026-12-13, 세특 부탁은 2026-12-17에 뺌)', () => {
  const want: [string, string | undefined, boolean][] = [
    ['class-teachers', 'myclass', false],
    ['course-overview', 'lookup', false],
    ['duty-roster', 'duty', false],
    ['room-mine', 'rooms', false]
  ];
  const open = { myclass: { mode: 'all' }, lookup: { mode: 'all' }, duty: { mode: 'all' }, rooms: { mode: 'all' } };
  for (const [name, feature, write] of want) {
    const op = findOp(name)!;
    assert.ok(op, name);
    assert.equal(op.level, 'teacher', name);
    assert.equal(op.feature, feature, name);
    assert.equal(!!op.write, write, name);
    // 쓰기(세특 작성 표시·부탁 지우기)는 2026-12-17부터 키 종류와 상관없이 닫힘
    const teacherOk = !write;
    assert.equal(TEACHER_KEY_OPS.indexOf(name) >= 0, teacherOk, `${name}: 선생님용 키 허용 목록`);
    const r = opAllowed(fakeCtx('teacher', true, open), op);
    if (teacherOk) assert.equal(r.ok, true, `${name}: 선생님용 키 됨`);
    else assert.equal(!r.ok && r.status, 403, `${name}: 선생님용 키 403`);
    assert.equal(opAllowed(fakeCtx('admin', true, open), op).ok, !write, `${name}: 관리자용 키`);
  }
});


test('주간 업무 계획 보기: 읽기 전용, 선생님용 키에도 엶(2026-12-13)', () => {
  const op = findOp('weekly-plan')!;
  assert.ok(op);
  assert.equal(op.level, 'teacher');
  assert.equal(op.feature, undefined);
  assert.equal(!!op.write, false);
  assert.ok(TEACHER_KEY_OPS.indexOf('weekly-plan') >= 0);
  assert.equal(opAllowed(fakeCtx('teacher', true), op).ok, true);
  assert.equal(opAllowed(fakeCtx('admin', true), op).ok, true);
  assert.ok(!OPS.some((o) => /weekly/.test(o.name) && o.write), '주간 업무 계획 쓰기 작업은 없음');
});

/** Claude 커넥터: OAuth(동적 등록 + PKCE) → 학교 로그인 → 허락 → 토큰 → MCP */
async function connectFlow(base: string, kind: 'teacher' | 'admin' | 'deny'): Promise<{ token?: string; redirect: string; clientId: string; verifier: string; code?: string }> {
  const reg = await j(post(`${base}/oauth/register`, { client_name: 'Claude', redirect_uris: ['https://claude.ai/api/mcp/auth_callback'] }));
  assert.equal(reg.status, 201);
  const clientId = String(reg.body.client_id);
  const verifier = 'v'.repeat(50);
  const challenge = createHash('sha256').update(verifier).digest('base64url');
  const q = new URLSearchParams({ response_type: 'code', client_id: clientId, redirect_uri: 'https://claude.ai/api/mcp/auth_callback', state: 'S1', code_challenge: challenge, code_challenge_method: 'S256' });
  const a = await fetch(`${base}/oauth/authorize?${q}`, { redirect: 'manual' });
  assert.equal(a.status, 302);
  const ms = new URL(a.headers.get('location') || '');
  assert.equal(ms.hostname, 'login.microsoftonline.com');
  assert.match(ms.searchParams.get('redirect_uri') || '', /\/setup\/callback$/);
  const cb = await fetch(`${base}/setup/callback?code=CODE&state=${ms.searchParams.get('state')}`);
  const html = await cb.text();
  assert.doesNotMatch(html, /rs[at]_[A-Za-z0-9_-]{43}/);
  const m = /P="([A-Za-z0-9_-]+)"/.exec(html);
  assert.ok(m, '허락 화면에 pendingId');
  // 키 만들기 화면의 고르기로는 못 씀
  assert.equal((await j(post(`${base}/setup/choose`, { pendingId: m![1], kind: 'admin' }))).status, 404);
  return { clientId, verifier, ...(await approve(base, m![1], kind, clientId, verifier)) };
}
async function approve(base: string, pendingId: string, kind: string, clientId: string, verifier: string): Promise<{ token?: string; redirect: string; code?: string }> {
  const ap = await j(post(`${base}/oauth/approve`, { pendingId, kind }));
  assert.equal(ap.status, 200);
  const back = new URL(String(ap.body.redirect));
  assert.equal(`${back.origin}${back.pathname}`, 'https://claude.ai/api/mcp/auth_callback');
  assert.equal(back.searchParams.get('state'), 'S1');
  const code = back.searchParams.get('code') || undefined;
  if (!code) return { redirect: back.toString() };
  const tokenReq = (v: string): Promise<Response> =>
    fetch(`${base}/oauth/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ grant_type: 'authorization_code', code, client_id: clientId, redirect_uri: 'https://claude.ai/api/mcp/auth_callback', code_verifier: v }).toString()
    });
  const t = await j(tokenReq(verifier));
  assert.equal(t.status, 200);
  assert.equal(t.body.token_type, 'Bearer');
  // 코드는 한 번만
  assert.equal((await j(tokenReq(verifier))).body.error, 'invalid_grant');
  return { token: String(t.body.access_token), redirect: back.toString(), code };
}
const rpc = (base: string, token: string | undefined, body: unknown): Promise<Response> =>
  fetch(`${base}/mcp`, { method: 'POST', headers: { 'Content-Type': 'application/json', Accept: 'application/json, text/event-stream', ...(token ? { Authorization: `Bearer ${token}` } : {}) }, body: JSON.stringify(body) });

test('Claude 커넥터: OAuth로 연결하고 MCP 도구로 부르기(선생님)', async () => {
  await withServer(async (base, calls) => {
    const pr = await j(fetch(`${base}/.well-known/oauth-protected-resource`));
    assert.match(String(pr.body.resource), /\/\/127\.0\.0\.1:\d+\/mcp$/);
    const as = await j(fetch(`${base}/.well-known/oauth-authorization-server`));
    assert.match(String(as.body.token_endpoint), /\/oauth\/token$/);
    assert.deepEqual(as.body.code_challenge_methods_supported, ['S256']);
    // 돌아갈 주소는 Claude만
    assert.equal((await j(post(`${base}/oauth/register`, { redirect_uris: ['https://evil.example/cb'] }))).status, 400);
    // 등록 안 된 클라이언트
    assert.equal((await fetch(`${base}/oauth/authorize?client_id=rsc_nope&response_type=code`)).status, 400);

    // 일반 선생님이 관리자용을 골라도 선생님용
    const c = await connectFlow(base, 'admin');
    assert.match(String(c.token), /^rst_/);

    const no = await rpc(base, undefined, { jsonrpc: '2.0', id: 1, method: 'initialize', params: {} });
    assert.equal(no.status, 401);
    assert.match(no.headers.get('www-authenticate') || '', /resource_metadata=".*\/\.well-known\/oauth-protected-resource"/);

    const init = await j(rpc(base, c.token, { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '1' } } }));
    assert.equal((init.body.result as { protocolVersion: string }).protocolVersion, '2025-06-18');
    const note = await rpc(base, c.token, { jsonrpc: '2.0', method: 'notifications/initialized' });
    assert.equal(note.status, 202);
    const tl = await j(rpc(base, c.token, { jsonrpc: '2.0', id: 2, method: 'tools/list' }));
    const tools = (tl.body.result as { tools: { name: string; description: string; inputSchema: { required?: string[] }; annotations: { readOnlyHint: boolean } }[] }).tools;
    assert.deepEqual(tools.map((t) => t.name), ['meals', 'send-chat']);
    assert.equal(tools[0].annotations.readOnlyHint, true);
    assert.match(tools[1].description, /확인을 받으세요/);
    assert.deepEqual(tools[1].inputSchema.required, ['to', 'text']);

    const call = await j(rpc(base, c.token, { jsonrpc: '2.0', id: 3, method: 'tools/call', params: { name: 'meals', arguments: { date: '2026-12-14' } } }));
    const content = (call.body.result as { content: { text: string }[]; isError?: boolean }).content;
    assert.deepEqual(JSON.parse(content[0].text), { role: 'teacher', op: 'meals' });
    assert.deepEqual(calls[calls.length - 1], { op: 'meals', args: { date: '2026-12-14' } });
    // 막힌 작업은 도구 오류로
    const blocked = await j(rpc(base, c.token, { jsonrpc: '2.0', id: 4, method: 'tools/call', params: { name: 'school-events', arguments: {} } }));
    assert.equal((blocked.body.result as { isError: boolean }).isError, true);
    // 없는 도구
    const unknown = await j(rpc(base, c.token, { jsonrpc: '2.0', id: 5, method: 'tools/call', params: { name: 'ops', arguments: {} } }));
    assert.equal((unknown.body.error as { code: number }).code, -32602);
    // 같은 토큰으로 기존 /v1도 됨(같은 키)
    assert.equal((await j(fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${c.token}` } }))).body.ok, true);
  });
});

test('Claude 커넥터: 관리자는 고르고, 거절하면 코드 없음', async () => {
  await withServer(async (base) => {
    const a = await connectFlow(base, 'admin');
    assert.match(String(a.token), /^rsa_/);
    const t = await connectFlow(base, 'teacher');
    assert.match(String(t.token), /^rst_/);
    const d = await connectFlow(base, 'deny');
    assert.equal(d.token, undefined);
    assert.equal(new URL(d.redirect).searchParams.get('error'), 'access_denied');
  }, 'admin');
});

test('학생 통합 자료를 읽지 못했으면 학생·담임·우리 반은 빈 결과 대신 까닭(503)', async () => {
  const ctx = {
    keyRole: 'teacher',
    access: { admin: false, myClasses: [], myHomerooms: [] },
    data: { settings: {}, students: [], homerooms: [], rosterError: '학생 통합 자료 파일을 읽지 못했습니다. 시트 없음' }
  } as unknown as ICtx;
  for (const name of ['homerooms', 'my-class', 'report-upload']) {
    await assert.rejects(
      () => findOp(name)!.run(ctx, { q: '김', activity: '시험 활동', preview: true, files: [] }),
      (e: Error & { status?: number }) => e.status === 503 && /학생 통합 자료를 읽지 못해/.test(e.message),
      name
    );
  }
  assert.throws(() => pickHomeroom(ctx, ''), /학생 통합 자료를 읽지 못해/);
});

test('통합 자료 오류가 든 결과는 30초만 쓰고, 503을 알린 뒤에는 바로 다시 읽음(검토 4회차 D1)', async () => {
  assert.equal(dataTtl({ rosterError: '잠김' }), DATA_ERROR_TTL_MS);
  assert.equal(dataTtl({ timetableError: '잠김' }), DATA_ERROR_TTL_MS);
  assert.equal(dataTtl({}), 10 * 60 * 1000);
  const me = { id: 'u', displayName: '선생님', userPrincipalName: 'u@x' };
  const bad = { settings: {}, students: [], homerooms: [], me, rosterError: '학생 통합 자료 파일을 읽지 못했습니다. 잠김' } as unknown as IAppData;
  const good = { settings: {}, students: [{ grade: 1, cls: 1, num: 1, name: '가' }], homerooms: [], me } as unknown as IAppData;
  let n = 0;
  let next = bad;
  const load0 = async (): Promise<IAppData> => {
    n++;
    return next;
  };
  // 설정 파일 다시 보기·사람별 상태 맞추기는 가짜로(진짜 Graph로 나가지 않게)
  const load = { load: load0, peek: async () => undefined, reinit: async () => undefined };
  const tokens = { getToken: async () => 't' } as never;
  const cfg = {} as IAppConfig;
  const realNow = Date.now;
  let now = 1_000_000;
  Date.now = () => now;
  try {
    forgetAppData();
    const c1 = await buildCtx('teacher', 'ttl-a', tokens, cfg, load);
    assert.equal(n, 1);
    // 10초 뒤: 아직 오류 결과를 쓴다
    now += 10_000;
    await buildCtx('teacher', 'ttl-a', tokens, cfg, load);
    assert.equal(n, 1);
    // 31초 뒤: 다시 읽는다(파일이 풀렸으면 명단이 돌아옴)
    next = good;
    now += 21_000;
    const c3 = await buildCtx('teacher', 'ttl-a', tokens, cfg, load);
    assert.equal(n, 2);
    assert.equal(c3.data.students.length, 1);
    // 정상 결과는 10분 동안 그대로
    now += 5 * 60 * 1000;
    await buildCtx('teacher', 'ttl-a', tokens, cfg, load);
    assert.equal(n, 2);
    // 503을 알리면 다음 요청은 곧바로 다시 읽는다
    forgetAppData();
    next = bad;
    const c4 = await buildCtx('teacher', 'ttl-a', tokens, cfg, load);
    assert.equal(n, 3);
    assert.throws(() => needRoster(c4), (e: Error & { status?: number }) => e.status === 503);
    next = good;
    now += 1000;
    await buildCtx('teacher', 'ttl-a', tokens, cfg, load);
    assert.equal(n, 4);
    assert.ok(c1);
  } finally {
    Date.now = realNow;
    forgetAppData();
  }
});

test('수업·분반 조회: 학생은 학번만, 이름으로는 찾지 않음(2026-12-17 개인정보 줄이기)', async () => {
  // 이름·계정은 모두 지어낸 것
  const s1 = { id: '10101', grade: 1, cls: 1, num: 1, name: '가상학생01', email: '26_10101@x.kr', senAccount: 'senx01', courses: [] as unknown[] };
  const s2 = { id: '10102', grade: 1, cls: 1, num: 2, name: '가상학생02', email: '26_10102@x.kr', courses: [] as unknown[] };
  const course = { key: 'k', grade: 1, block: 'A', section: 1, subject: '물리학', short: '물리', teacher: '가상선생', room: '101', course: '', remark: '', students: [s1, s2] };
  s1.courses.push(course);
  s2.courses.push(course);
  const ctx = {
    keyRole: 'teacher',
    access: { admin: false, myClasses: [], myHomerooms: [] },
    data: {
      settings: {},
      me: { displayName: '가상선생', userPrincipalName: 't@x.kr' },
      students: [s1, s2],
      homerooms: [],
      timetable: { courses: [course], students: [s1, s2], byId: { '10101': s1, '10102': s2 }, unmatchedRows: 0, emptyRows: 0, warnings: [] }
    }
  } as unknown as ICtx;
  const r = (await findOp('courses')!.run(ctx, { grade: 1, withStudents: true })) as { courses: { roster: string[] }[] };
  assert.deepEqual(r.courses[0].roster, ['10101', '10102']);
  const one = await findOp('courses')!.run(ctx, { q: '10101' });
  const text = JSON.stringify(one);
  assert.match(text, /10101/);
  assert.doesNotMatch(text, /가상학생|26_10101|senx01/);
  assert.deepEqual(JSON.parse(JSON.stringify(await findOp('courses')!.run(ctx, { q: '1-1-2' }))).students.map((s: { id: string }) => s.id), ['10102']);
  await assert.rejects(() => findOp('courses')!.run(ctx, { q: '가상학생01' }), (e: Error & { status?: number }) => e.status === 400 && /이름으로는 찾지 않습니다/.test(e.message));
  assert.doesNotMatch(findOp('courses')!.summary, /email|senAccount/);
});

test('수업 조회: 선생님은 내 담임 반·내 수업 학생만, 다른 수업은 학생 수만(관리자용 키+관리자는 전체, 2026-12-17)', async () => {
  // 이름·계정은 모두 지어낸 것
  const mk = (id: string, grade: number, cls: number, num: number) => ({ id, grade, cls, num, name: `가상${id}`, email: `${id}@x.kr`, courses: [] as unknown[] });
  const a1 = mk('10101', 1, 1, 1); // 내 수업
  const b1 = mk('10201', 1, 2, 1); // 남의 수업, 내 담임 반 아님
  const c1 = mk('10301', 1, 3, 1); // 남의 수업, 내 담임 반(1-3)
  const mineC = { key: 'm', grade: 1, block: 'A', section: 1, subject: '물리학', short: '물리', teacher: '가상선생', room: '101', course: '', remark: '', students: [a1] };
  const otherC = { key: 'o', grade: 1, block: 'B', section: 1, subject: '화학', short: '화학', teacher: '다른선생', room: '102', course: '', remark: '', students: [b1, c1] };
  a1.courses.push(mineC);
  b1.courses.push(otherC);
  c1.courses.push(otherC);
  const data = {
    settings: {},
    me: { displayName: '가상선생', userPrincipalName: 't@x.kr' },
    students: [a1, b1, c1],
    homerooms: [],
    timetable: { courses: [mineC, otherC], students: [a1, b1, c1], byId: { '10101': a1, '10201': b1, '10301': c1 }, unmatchedRows: 0, emptyRows: 0, warnings: [] }
  };
  const teacher = { keyRole: 'teacher', access: { admin: true, myClasses: [{ grade: 1, cls: 3 }], myHomerooms: [{ grade: 1, cls: 3 }] }, data } as unknown as ICtx;
  const op = findOp('courses')!;
  assert.equal(((await op.run(teacher, { q: '10101' })) as { found: number }).found, 1, '내 수업 학생');
  assert.equal(((await op.run(teacher, { q: '1-3-1' })) as { found: number }).found, 1, '내 담임 반 학생');
  await assert.rejects(() => op.run(teacher, { q: '10201' }), (e: Error & { status?: number }) => e.status === 403 && /내 담임 반 학생이나 내가 가르치는 수업 학생만/.test(e.message));
  const g = (await op.run(teacher, { grade: 1, withStudents: true })) as { courses: { subject: string; roster?: string[]; students: number }[]; note?: string };
  assert.deepEqual(g.courses.find((c) => c.subject === '물리학')!.roster, ['10101']);
  const other = g.courses.find((c) => c.subject === '화학')!;
  assert.equal(other.roster, undefined, '남의 수업 학번 명단은 안 나옴');
  assert.equal(other.students, 2, '학생 수는 나옴');
  assert.match(String(g.note), /내가 가르치는 수업만/);
  // 관리자용 키로 부른 앱 관리자는 전체
  const admin = { ...teacher, keyRole: 'admin' } as unknown as ICtx;
  assert.equal(((await op.run(admin, { q: '10201' })) as { found: number }).found, 1);
  assert.deepEqual(((await op.run(admin, { grade: 1, withStudents: true })) as { courses: { subject: string; roster?: string[] }[] }).courses.find((c) => c.subject === '화학')!.roster, ['10201', '10301']);
  // 관리자용 키여도 앱 관리자가 아니면 선생님과 같음
  const notAdmin = { ...admin, access: { ...teacher.access, admin: false } } as unknown as ICtx;
  await assert.rejects(() => op.run(notAdmin, { q: '10201' }), (e: Error & { status?: number }) => e.status === 403);
});

// ── 1회차 고침(A-1·A-3·A-4·A-5·M-1·M-2) ──

test('시간대: UTC 서버여도 한국 시각으로 오늘·요일·시각·학년도를 셈(한국 00:30)', () => {
  const saved = process.env.TZ;
  try {
    // UTC 서버 흉내: 한국 2026-12-14(월) 00:30 = UTC 2026-12-13(일) 15:30
    process.env.TZ = 'UTC';
    const at = new Date(Date.UTC(2026, 11, 13, 15, 30));
    assert.equal(isSeoulTime(), false);
    assert.equal(isoDate(at), '2026-12-13', 'UTC 그대로면 어제(고치기 전 문제)');
    assert.equal(useSeoulTime(), true);
    assert.equal(process.env.TZ, 'Asia/Seoul');
    assert.equal(isoDate(at), '2026-12-14');
    assert.equal(at.getDay(), 1, '월요일');
    assert.equal(at.getHours(), 0);
    assert.equal(at.getMinutes(), 30);
    // 월말·3월 1일 경계: 한국 2027-03-01 00:30 = UTC 2027-02-28 15:30
    const mar1 = new Date(Date.UTC(2027, 1, 28, 15, 30));
    assert.equal(isoMonth(mar1), '2027-03');
    assert.equal(currentSchoolYear(mar1), 2027);
    // 특별실: 어제는 지난 날, 오늘 1교시(09:40 끝)는 00:30에는 아직 안 지남, 10:00에는 지남
    const rs = { list: [], periodEnds: ['09:40'] };
    assert.match(String(bookableError('2026-12-13', isoDate(at))), /지난 날|주말/);
    assert.equal(bookableError('2026-12-14', isoDate(at)), undefined);
    assert.equal(isPastSlot('2026-12-14', 1, at, rs), false);
    assert.equal(isPastSlot('2026-12-14', 1, new Date(Date.UTC(2026, 11, 14, 1, 0)), rs), true);
    assert.equal(isPastSlot('2026-12-13', 1, at, rs), true);
  } finally {
    // 이 파일의 다른 시험도 한국 시각으로
    process.env.TZ = saved;
    useSeoulTime();
  }
});

test('room-book: 한국 시각으로 지난 날·지난 교시를 거부하고, 날짜를 빼면 한국 오늘', async (t) => {
  const saved = process.env.TZ;
  process.env.TZ = 'UTC';
  try {
    useSeoulTime();
    const graph = new Proxy({}, { get: () => () => Promise.reject(new Error('GRAPH')) });
    const ctx = {
      graph,
      myName: '가상선생',
      myEmail: 't@x.kr',
      data: { me: { id: 'u1' }, settingsLoc: { driveId: 'd', siteId: 's' }, settings: { rooms: { list: [{ id: 'r1', name: '과학실' }], periodEnds: ['09:40', '10:40'] } } }
    } as unknown as ICtx;
    const book = (args: Record<string, unknown>): Promise<unknown> => findOp('room-book')!.run(ctx, { room: 'r1', period: 1, what: '실험', ...args });
    // 한국 2026-12-14(월) 00:30
    t.mock.timers.enable({ apis: ['Date'], now: Date.UTC(2026, 11, 13, 15, 30) });
    await assert.rejects(book({ date: '2026-12-11' }), /지난 날/);
    // 날짜를 빼면 한국 오늘(월). UTC 날짜(일요일)였다면 주말이라 거부됐을 것 → 검사를 지나 저장 단계(GRAPH)까지 감
    await assert.rejects(book({}), /GRAPH/);
    await assert.rejects(book({ date: '2026-12-14' }), /GRAPH/);
    // 한국 10:00: 1교시(09:40 끝)는 지남, 2교시는 아직
    t.mock.timers.setTime(Date.UTC(2026, 11, 14, 1, 0));
    await assert.rejects(book({ date: '2026-12-14' }), /1교시는 이미 끝났습니다/);
    await assert.rejects(book({ date: '2026-12-14', period: 2 }), /GRAPH/);
  } finally {
    process.env.TZ = saved;
    useSeoulTime();
  }
});

test('poll-vote 보기 번호: 0부터의 정수만, 범위 안, 하나 고르기는 하나', () => {
  assert.deepEqual(choiceArgs({ c: [2, 0, 2] }, 'c', 3, true), [0, 2]);
  assert.deepEqual(choiceArgs({ c: '1, 0' }, 'c', 3, true), [0, 1]);
  assert.deepEqual(choiceArgs({ c: 1 }, 'c', 3, false), [1]);
  assert.deepEqual(choiceArgs({ c: ['2'] }, 'c', 3, false), [2]);
  for (const bad of [[1.5], [-1], [3], ['a'], ['1.0'], [null], [NaN], [true], '1.5'])
    assert.throws(() => choiceArgs({ c: bad }, 'c', 3, true), (e: Error & { status?: number }) => e.status === 400, JSON.stringify(bad));
  assert.throws(() => choiceArgs({}, 'c', 3, true), /고른 보기가 없습니다/);
  assert.throws(() => choiceArgs({ c: [0, 1] }, 'c', 3, false), /하나만/);
});

test('키 목록: 동시에 여러 키를 만들어도 목록에서 사라지지 않음(ETag)', async () => {
  const st = store();
  const book = new KeyBook(st, tk());
  const made = await Promise.all(Array.from({ length: 12 }, (_, i) => book.create({ role: 'teacher', email: `t${i}@x`, name: `선생님${i}`, refreshToken: `rt${i}` })));
  const ids = (await book.list()).map((k) => k.id).sort();
  assert.deepEqual(ids, made.map((m) => m.info.id).sort());
  // 다른 인스턴스가 끼어든 경우: 첫 조건부 쓰기 직전에 남이 목록을 바꿈 → 다시 읽고 다시 해서 둘 다 남음
  let sneak = true;
  const racing: IStore = {
    get: (n) => st.get(n),
    put: (n, t) => st.put(n, t),
    remove: (n) => st.remove(n),
    getTagged: (n) => st.getTagged(n),
    list: (p) => st.list(p),
    putIf: async (n, t, e) => {
      if (sneak && n === 'keys/index.json') {
        sneak = false;
        await new KeyBook(st, tk()).create({ role: 'teacher', email: 'other@x', name: '다른 인스턴스', refreshToken: 'rt' });
      }
      return st.putIf(n, t, e);
    }
  };
  const mine = await new KeyBook(racing, tk()).create({ role: 'teacher', email: 'me@x', name: '나', refreshToken: 'rt' });
  const after = await book.list();
  assert.equal(after.length, 14);
  assert.ok(after.some((k) => k.id === mine.info.id));
  assert.ok(after.some((k) => k.email === 'other@x'));
  // 지우기도 겹쳐서: 동시에 지워도 남은 키 목록이 맞음
  await Promise.all(made.slice(0, 6).map((m) => book.revoke(m.info.id)));
  assert.equal((await book.list()).length, 8);
});

test('DELETE /v1/key: 목록에 없는 키도 지우고, 못 지우면 거짓으로 성공이라 하지 않음', async () => {
  const run = async (st: IStore, fn: (base: string, book: KeyBook) => Promise<void>): Promise<void> => {
    const key = tk();
    const srv = createServer({
      store: st,
      tokenKey: key,
      auth: { tenantId: 't', clientId: 'c' },
      hooks: { runOp: async () => ({}) }
    });
    await new Promise<void>((r) => srv.listen(0, '127.0.0.1', r));
    try {
      await fn(`http://127.0.0.1:${(srv.address() as AddressInfo).port}`, new KeyBook(st, key));
    } finally {
      srv.close();
    }
  };
  const del = (base: string, k: string): Promise<{ status: number; body: Record<string, unknown> }> => j(fetch(`${base}/v1/key`, { method: 'DELETE', headers: { Authorization: `Bearer ${k}` } }));
  const who = { role: 'teacher' as const, email: 't@x', name: '가상선생', refreshToken: 'rt' };
  // 1) 목록(index)에서 빠진 키(예전 경쟁으로 사라진 줄)
  const st1 = store();
  await run(st1, async (base, book) => {
    const { key } = await book.create(who);
    await st1.put('keys/index.json', '[]');
    const r = await del(base, key);
    assert.equal(r.status, 200);
    assert.equal(await book.find(key), undefined, '기록 파일이 지워짐');
    assert.equal((await j(fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${key}` } }))).status, 401);
  });
  // 2) 저장소가 지우기를 못 하면 500(키는 그대로 살아 있음을 숨기지 않음)
  const st2 = store();
  const stuck: IStore = { get: (n) => st2.get(n), put: (n, t) => st2.put(n, t), remove: async () => undefined, getTagged: (n) => st2.getTagged(n), putIf: (n, t, e) => st2.putIf(n, t, e), list: (p) => st2.list(p) };
  await run(stuck, async (base, book) => {
    const { key } = await book.create(who);
    const r = await del(base, key);
    assert.equal(r.status, 500);
    assert.equal(r.body.ok, false);
    assert.match(String(r.body.error), /지우지 못했습니다/);
  });
});

test('장치 코드(코드 로그인)는 꺼져 있음: 시작·확인 모두 410, 화면에도 없음', async () => {
  await withServer(async (base) => {
    const s = await j(post(`${base}/setup/start`, { label: '피클', mode: 'device' }));
    assert.equal(s.status, 410);
    assert.equal(s.body.userCode, undefined);
    assert.equal(s.body.flowId, undefined);
    // 브라우저 로그인 flowId로도 poll로는 키를 못 받음
    const b = await j(post(`${base}/setup/start`, { label: '피클' }));
    const p = await j(post(`${base}/setup/poll`, { flowId: b.body.flowId }));
    assert.equal(p.status, 410);
    assert.equal(p.body.key, undefined);
    const html = await (await fetch(`${base}/setup`)).text();
    assert.doesNotMatch(html, /setup\/poll|mode='device'|코드로 로그인/);
    // 보통 브라우저 로그인은 그대로 됨
    assert.match(String((await browserLogin(base)).key), /^rst_/);
  });
});

// ── 2회차(API 틀·배포) ──

/** 가짜 훅으로 서버 하나 띄우기 */
async function serve(
  hooks: NonNullable<Parameters<typeof createServer>[0]['hooks']>,
  fn: (base: string, book: KeyBook, st: DirStore, srv: ReturnType<typeof createServer>) => Promise<void>
): Promise<void> {
  const st = store();
  const key = tk();
  const srv = createServer({ store: st, tokenKey: key, auth: { tenantId: 't', clientId: 'c' }, hooks });
  await new Promise<void>((r) => srv.listen(0, '127.0.0.1', r));
  try {
    await fn(`http://127.0.0.1:${(srv.address() as AddressInfo).port}`, new KeyBook(st, key), st, srv);
  } finally {
    srv.close();
  }
}

/** 진짜 runOp 경로(권한 확인·명단 확인)를 가짜 앱 자료로 돌린다 */
function realPathHooks(state: { admin: boolean; roster: boolean; email?: string }): NonNullable<Parameters<typeof createServer>[0]['hooks']> {
  const ctxOf = (role: 'admin' | 'teacher'): ICtx =>
    ({
      keyRole: role,
      graph: {},
      cfg: {},
      data: { settings: {}, me: { displayName: '가상선생', id: 'oid-1' }, students: [], homerooms: [] },
      myName: '가상선생',
      myEmail: state.email || 'me@x',
      access: { admin: state.admin, myClasses: [], myHomerooms: [], classChange: false, duty: false, m365: false, training: false }
    }) as unknown as ICtx;
  return {
    redeemCode: async () => ({ access_token: 'x.e30.y', refresh_token: 'rt', expires_in: 3600 }),
    checkCreator: async () => ({ email: state.email || 'me@x', name: '가상선생', admin: state.admin }),
    ctxFor: async (role) => ctxOf(role),
    inRoster: async () => state.roster
  };
}
const getOp = (base: string, key: string, op: string): Promise<{ status: number; body: Record<string, unknown> }> =>
  j(fetch(`${base}/v1/ops/${op}`, { headers: { Authorization: `Bearer ${key}` } }));

test('키 기간: 만든 학년도 끝(2월 마지막 날)까지, 새 학년도 첫날 0시(한국 시각)부터 못 씀(2026-12-17)', () => {
  assert.equal(schoolYearAt(Date.parse('2026-12-10T01:00:00Z')), 2026);
  assert.equal(schoolYearAt(Date.parse('2026-02-28T14:59:00Z')), 2025, '한국 시각 2월 28일 23:59는 지난 학년도');
  assert.equal(schoolYearAt(Date.parse('2026-02-28T15:00:00Z')), 2026, '한국 시각 3월 1일 0시부터 새 학년도');
  assert.equal(keyLastDay('2026-12-10T01:00:00Z'), '2027-02-28');
  assert.equal(keyLastDay('2026-02-28T15:00:00Z'), '2027-02-28');
  assert.equal(keyLastDay('2027-03-05T01:00:00Z'), '2028-02-29', '윤년 2월');
  assert.equal(keyLastDay('2026-02-20T01:00:00Z'), '2026-02-28');
  assert.equal(keyExpiresAt('2026-12-10T01:00:00Z'), Date.parse('2027-03-01T00:00:00+09:00'));
  const rec = { createdAt: '2026-12-10T01:00:00Z' };
  assert.equal(keyExpired(rec, Date.parse('2027-02-28T23:59:59+09:00')), false);
  assert.equal(keyExpired(rec, Date.parse('2027-03-01T00:00:00+09:00')), true);
  assert.equal(keyExpired({ createdAt: '' }), true, '만든 날을 모르는 기록은 끝난 것으로');
  assert.equal(keyLastDay(''), '');
});

test('키 기간: 지난 학년도에 만든 키는 401로 새로 만들라고 안내, 키 목록에 쓸 수 있는 날이 보임(2026-12-17)', async () => {
  const state = { admin: true, roster: true };
  await serve(realPathHooks(state), async (base, book, st) => {
    const made = await book.create({ role: 'teacher', email: 'me@x', name: '가상선생', oid: 'oid-1', label: '피클', refreshToken: 'rt' });
    const hash = hashKey(made.key);
    const rec = JSON.parse(String(await st.get(`keys/${hash}.json`)));
    await st.put(`keys/${hash}.json`, JSON.stringify({ ...rec, createdAt: '2025-12-01T01:00:00.000Z' }));
    const idx = JSON.parse(String(await st.get('keys/index.json'))) as { hash: string }[];
    await st.put('keys/index.json', JSON.stringify(idx.map((r) => (r.hash === hash ? { ...r, createdAt: '2025-12-01T01:00:00.000Z' } : r))));
    const r = await j(fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${made.key}` } }));
    assert.equal(r.status, 401);
    assert.match(JSON.stringify(r.body), /학년도가 끝나\(2026-02-28까지\)/);
    assert.match(JSON.stringify(r.body), /새 학년도에 키 만들기 화면에서 다시 만들/);
    const fresh = await book.create({ role: 'teacher', email: 'me@x', name: '가상선생', oid: 'oid-1', label: '피클', refreshToken: 'rt' });
    assert.equal((await j(fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${fresh.key}` } }))).status, 200);
  });
});

test('진짜 작업 경로: 선생님용 키는 관리자 작업 403, 명단에서 빠지면 403, 관리자에서 빠지면 관리자 작업 403(A-7·A-8·A-42)', async () => {
  const state = { admin: false, roster: true };
  await serve(realPathHooks(state), async (base) => {
    const t = String((await browserLogin(base, { label: '피클' })).key);
    assert.match(t, /^rst_/);
    const me = await getOp(base, t, 'me');
    assert.equal(me.status, 200);
    assert.equal((me.body.result as { keyRole: string }).keyRole, 'teacher');
    // 선생님용 키로 관리자 작업
    assert.equal((await getOp(base, t, 'admin-keys')).status, 403);
  });
  // 명단에서 빠진 계정의 키(처음 확인부터 명단에 없음)
  const gone = { admin: false, roster: true };
  await serve(realPathHooks(gone), async (base) => {
    const t = String((await browserLogin(base, { label: '피클' })).key);
    gone.roster = false;
    const r = await getOp(base, t, 'me');
    assert.equal(r.status, 403);
    assert.match(String(r.body.error), /선생님 명단에 없습니다/);
  });
  // 관리자용 키: 관리자일 때는 키 목록, 관리자에서 빠지면 바로 403(10분 묶음 자료를 기다리지 않음)
  const adm = { admin: true, roster: true };
  await serve(realPathHooks(adm), async (base) => {
    const s = await browserLogin(base, { label: '관리' });
    const pid = /C="([A-Za-z0-9_-]+)"/.exec(s.html);
    assert.ok(pid, '관리자는 키 종류를 고름');
    const ch = await j(post(`${base}/setup/choose`, { pendingId: pid![1], kind: 'admin' }));
    const a = String(ch.body.key);
    assert.match(a, /^rsa_/);
    const list = await getOp(base, a, 'admin-keys');
    assert.equal(list.status, 200);
    assert.equal((list.body.result as unknown[]).length, 1);
    adm.admin = false;
    const no = await getOp(base, a, 'admin-keys');
    assert.equal(no.status, 403);
    assert.match(String(no.body.error), /관리자가 아닙니다/);
  });
});

test('관리자가 지운 키는 바로 401, 지운 키의 토큰 저장은 기록을 되살리지 않음(A-42)', async () => {
  const st = store();
  const book = new KeyBook(st, tk());
  const { key, info } = await book.create({ role: 'teacher', email: 't@x', name: '가상선생', refreshToken: 'rt' });
  const f = await book.find(key);
  assert.ok(await book.revoke(info.id));
  assert.equal(await book.rotate(f!.hash, 'rt2'), false);
  assert.equal(await book.find(key), undefined);
  assert.deepEqual(await st.list('keys/'), (await st.list('keys/')).filter((x) => x.name === 'keys/index.json'));

  const adm = { admin: true, roster: true };
  await serve(realPathHooks(adm), async (base, bk) => {
    const made = await bk.create({ role: 'teacher', email: 'o@x', name: '다른선생', refreshToken: 'rt' });
    const admin = await bk.create({ role: 'admin', email: 'me@x', name: '가상선생', refreshToken: 'rt' });
    assert.equal((await getOp(base, made.key, 'me')).status, 200);
    const rv = await j(post(`${base}/v1/ops/admin-key-revoke`, { id: made.info.id }, admin.key));
    assert.equal(rv.status, 200);
    assert.equal((await getOp(base, made.key, 'me')).status, 401);
  });
});

test('키 목록에서 빠진 키 찾기·다시 넣기(R1F-20), 마지막 사용 시각(A-6)', async () => {
  const adm = { admin: true, roster: true };
  await serve(realPathHooks(adm), async (base, book, st) => {
    const lost = await book.create({ role: 'teacher', email: 'l@x', name: '빠진선생', refreshToken: 'rt' });
    const admin = await book.create({ role: 'admin', email: 'me@x', name: '가상선생', refreshToken: 'rt' });
    // 목록에서 lost가 빠지고, 기록 없는 줄 하나가 남은 상태
    const idx = (await book.list()).filter((k) => k.id !== lost.info.id);
    await st.put('keys/index.json', JSON.stringify([...idx, { id: 'ghost', role: 'teacher', email: 'g@x', name: '없음', createdAt: '', hash: 'ghost-hash' }]));
    const look = await j(post(`${base}/v1/ops/admin-keys-reconcile`, {}, admin.key));
    assert.equal(look.status, 200);
    const r = look.body.result as { orphans: { id: string }[]; dangling: { id: string }[]; fixed: boolean };
    assert.deepEqual(r.orphans.map((o) => o.id), [lost.info.id]);
    assert.deepEqual(r.dangling.map((o) => o.id), ['ghost']);
    assert.equal(r.fixed, false);
    assert.equal((await book.list()).some((k) => k.id === lost.info.id), false, 'fix 없이 바꾸지 않음');
    const fix = await j(post(`${base}/v1/ops/admin-keys-reconcile`, { fix: true }, admin.key));
    assert.equal((fix.body.result as { fixed: boolean }).fixed, true);
    const now = await book.list();
    assert.equal(now.some((k) => k.id === lost.info.id), true);
    assert.equal(now.some((k) => k.id === 'ghost'), false);
    // 이제 관리자가 지울 수 있음
    assert.equal((await j(post(`${base}/v1/ops/admin-key-revoke`, { id: lost.info.id }, admin.key))).status, 200);
    assert.equal((await getOp(base, lost.key, 'me')).status, 401);
    // 마지막 사용 시각이 키 목록에 보임
    await new Promise((r2) => setTimeout(r2, 50));
    const keys = (await getOp(base, admin.key, 'admin-keys')).body.result as { id: string; lastUsedAt?: string }[];
    assert.ok(keys.find((k) => k.id === admin.info.id)!.lastUsedAt);
  });
});

test('요청 주소: X-Forwarded-For는 마지막 값(앞단이 붙인 것), 포트는 뗌(A-12)', () => {
  const ip = (h: Record<string, string>): string => clientIp({ headers: h, socket: { remoteAddress: '10.0.0.9' } } as never);
  assert.equal(ip({ 'x-forwarded-for': '1.2.3.4, 203.0.113.5:4432' }), '203.0.113.5');
  assert.equal(ip({ 'x-forwarded-for': 'fake' }), 'fake');
  assert.equal(ip({ 'x-client-ip': '198.51.100.7' }), '198.51.100.7');
  assert.equal(ip({}), '10.0.0.9');
  assert.equal(ip({ 'x-forwarded-for': '[2001:db8::1]:443' }), '2001:db8::1');
  const lim = new Limiter(3, 60_000, 2);
  assert.equal([1, 2, 3, 4].map(() => lim.ok('a')).join(), 'true,true,true,false');
  // 키가 많아져도 다른 주소 기록을 한꺼번에 지우지 않음(오래 안 온 것부터)
  lim.ok('b');
  lim.ok('c');
  assert.equal(lim.ok('c'), true);
});

test('MCP: 지운 키·로그인 만료는 HTTP 401 + WWW-Authenticate invalid_token(A-10)', async () => {
  let expired = false;
  await serve(
    {
      redeemCode: async () => ({ access_token: 'x.e30.y', refresh_token: 'rt', expires_in: 3600 }),
      checkCreator: async () => ({ email: 'me@x', name: '가상선생', admin: false }),
      runOp: async (_r, _h, op) => {
        if (expired) throw Object.assign(new Error('Microsoft 로그인이 만료되었습니다.'), { status: 401 });
        return op === 'ops' ? [{ name: 'meals', summary: '급식', write: false, params: {} }] : { ok: 1 };
      }
    },
    async (base, book) => {
      const { key } = await book.create({ role: 'teacher', email: 'me@x', name: '가상선생', refreshToken: 'rt' });
      const ok = await rpc(base, key, { jsonrpc: '2.0', id: 1, method: 'tools/list' });
      assert.equal(ok.status, 200);
      expired = true;
      const r = await rpc(base, key, { jsonrpc: '2.0', id: 2, method: 'tools/call', params: { name: 'meals', arguments: {} } });
      assert.equal(r.status, 401);
      const h = r.headers.get('www-authenticate') || '';
      assert.match(h, /error="invalid_token"/);
      assert.match(h, /resource_metadata="/);
      assert.equal(((await r.json()) as { error: { code: number } }).error.code, -32001);
      // 지운 키
      const del = await rpc(base, 'rst_' + 'B'.repeat(43), { jsonrpc: '2.0', id: 3, method: 'tools/list' });
      assert.equal(del.status, 401);
      assert.match(del.headers.get('www-authenticate') || '', /invalid_token/);
      // /v1은 WWW-Authenticate 없이 401
      const v1 = await fetch(`${base}/v1/ops`, { headers: { Authorization: 'Bearer rst_' + 'B'.repeat(43) } });
      assert.equal(v1.status, 401);
      assert.equal(v1.headers.get('www-authenticate'), null);
    }
  );
});

test('OAuth: 키는 토큰을 받을 때 만들고, 틀린 verifier로는 코드가 타지 않으며, 다시 연결하면 예전 커넥터 키를 지움(A-9·A-11)', async () => {
  await withServer(async (base) => {
    const reg = await j(post(`${base}/oauth/register`, { redirect_uris: ['https://claude.ai/api/mcp/auth_callback'], client_name: 'Claude' }));
    const clientId = String(reg.body.client_id);
    const verifier = 'w'.repeat(50);
    const challenge = createHash('sha256').update(verifier).digest('base64url');
    const once = async (): Promise<string> => {
      const q = new URLSearchParams({ response_type: 'code', client_id: clientId, redirect_uri: 'https://claude.ai/api/mcp/auth_callback', state: 'S1', code_challenge: challenge, code_challenge_method: 'S256' });
      const a = await fetch(`${base}/oauth/authorize?${q}`, { redirect: 'manual' });
      const ms = new URL(a.headers.get('location') || '');
      assert.match(ms.searchParams.get('state') || '', /^mcp_/);
      const html = await (await fetch(`${base}/setup/callback?code=CODE&state=${ms.searchParams.get('state')}`)).text();
      const pid = /P="([A-Za-z0-9_-]+)"/.exec(html)![1];
      const ap = await j(post(`${base}/oauth/approve`, { pendingId: pid, kind: 'teacher' }));
      return String(new URL(String(ap.body.redirect)).searchParams.get('code'));
    };
    const tokenReq = (code: string, v: string): Promise<{ status: number; body: Record<string, unknown> }> =>
      j(
        fetch(`${base}/oauth/token`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
          body: new URLSearchParams({ grant_type: 'authorization_code', code, client_id: clientId, redirect_uri: 'https://claude.ai/api/mcp/auth_callback', code_verifier: v }).toString()
        })
      );
    const c1 = await once();
    assert.equal((await tokenReq(c1, 'x'.repeat(50))).body.error, 'invalid_grant');
    const t1 = await tokenReq(c1, verifier);
    assert.equal(t1.status, 200, '틀린 verifier 뒤에도 맞는 verifier로 받음');
    const k1 = String(t1.body.access_token);
    assert.equal((await fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${k1}` } })).status, 200);
    const c2 = await once();
    const k2 = String((await tokenReq(c2, verifier)).body.access_token);
    assert.notEqual(k1, k2);
    assert.equal((await fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${k1}` } })).status, 401, '예전 커넥터 키는 지워짐');
    const g = await j(fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${k2}` } }));
    assert.equal((g.body.result as { connector?: boolean }).connector, true);
  });
});

test('내 키 보기·지우기: 로그인한 본인 키만(A-11·R1U)', async () => {
  await serve({ ...realPathHooks({ admin: false, roster: true }), identify: async () => ({ email: 'me@x' }) }, async (base, book) => {
    await book.create({ role: 'teacher', email: 'other@x', name: '다른선생', refreshToken: 'rt', label: '남의 키' });
    const mine = String((await browserLogin(base, { label: '내 키' })).key);
    const s = await j(post(`${base}/setup/start`, { purpose: 'manage' }));
    assert.equal(s.status, 200);
    const html = await (await fetch(`${base}/setup/callback?code=CODE&state=${s.body.flowId}`)).text();
    assert.doesNotMatch(html, /rs[at]_[A-Za-z0-9_-]{43}/, '키를 새로 만들지 않음');
    const sid = /M="([A-Za-z0-9_-]+)"/.exec(html)![1];
    // 관리 로그인은 키 고르기로 못 씀
    assert.equal((await j(post(`${base}/setup/choose`, { pendingId: sid, kind: 'teacher' }))).status, 404);
    const l = await j(post(`${base}/setup/mykeys`, { session: sid }));
    assert.equal(l.status, 200);
    const keys = l.body.keys as { id: string; label: string }[];
    assert.deepEqual(keys.map((k) => k.label), ['내 키']);
    assert.equal((await j(post(`${base}/setup/mykeys/revoke`, { session: sid, id: 'nope' }))).status, 404);
    assert.equal((await j(post(`${base}/setup/mykeys/revoke`, { session: sid, id: keys[0].id }))).status, 200);
    assert.equal((await fetch(`${base}/v1/ops`, { headers: { Authorization: `Bearer ${mine}` } })).status, 401);
    assert.equal((await j(post(`${base}/setup/mykeys`, { session: 'bad' }))).status, 404);
  });
});

test('같은 쓰기 다시 보내기: Idempotency-Key가 있을 때만 하나로, 다른 내용에 같은 키는 422, 504 뒤 다시 보내면 앞 결과(A-13·R2C-14)', async () => {
  let n = 0;
  let slow = 80;
  // 40회차 R40C-1: 작업이 끝난 때를 시험이 알고 기다림(고정 대기만 두면 과정이 잠깐 멈출 때 작업 끝과 다음 요청이 겹쳐 흔들림)
  let ended: Promise<void> = Promise.resolve();
  /** 마지막 send-chat 작업이 끝나고 서버가 끝난 시각(r.at)을 적을 때까지 */
  const afterEnd = async (): Promise<void> => {
    await ended;
    await new Promise((r) => setTimeout(r, 0));
  };
  await serve(
    {
      runOp: async (_r, _h, op) => {
        if (op === 'send-chat') {
          n++;
          const mine = n;
          let end!: () => void;
          ended = new Promise<void>((r) => (end = r));
          await new Promise((r) => setTimeout(r, slow));
          end();
          return { n: mine };
        }
        return { n };
      }
    },
    async (base, book) => {
      const { key } = await book.create({ role: 'teacher', email: 'me@x', name: '가상선생', refreshToken: 'rt' });
      const body = { to: ['a@x'], text: '안녕' };
      // 키 없이 같은 값을 동시에 두 번: 일부러 두 번 보낸 것일 수 있어 두 번 한다
      await Promise.all([j(post(`${base}/v1/ops/send-chat`, body, key)), j(post(`${base}/v1/ops/send-chat`, { text: '안녕', to: ['a@x'] }, key))]);
      assert.equal(n, 2);
      const idem = (k: string, b: unknown = body): Promise<{ status: number; body: Record<string, unknown> }> =>
        j(fetch(`${base}/v1/ops/send-chat`, { method: 'POST', headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${key}`, 'Idempotency-Key': k }, body: JSON.stringify(b) }));
      // 같은 Idempotency-Key: 도는 중이어도, 끝난 뒤에도 한 번만
      const [a, b] = await Promise.all([idem('k-1'), idem('k-1')]);
      assert.equal(n, 3);
      assert.deepEqual(a.body.result, b.body.result);
      assert.deepEqual((await idem('k-1')).body.result, a.body.result);
      assert.equal(n, 3);
      // 같은 키를 다른 내용에: 앞 결과를 엉뚱하게 주지 않고 422
      const other = await idem('k-1', { to: ['b@x'], text: '다른 글' });
      assert.equal(other.status, 422);
      assert.match(String(other.body.error), /Idempotency-Key/);
      assert.equal(n, 3);
      // 시간 한도(504)로 결과를 못 받은 요청은 같은 값으로 다시 보내면 새로 하지 않고 앞 결과
      const saved = process.env.RS_OP_TIMEOUT_MS;
      process.env.RS_OP_TIMEOUT_MS = '30';
      slow = 120;
      try {
        const late = await j(post(`${base}/v1/ops/send-chat`, { to: ['c@x'], text: '늦음' }, key));
        assert.equal(late.status, 504);
        assert.equal(n, 4);
        await afterEnd();
        const again = await j(post(`${base}/v1/ops/send-chat`, { to: ['c@x'], text: '늦음' }, key));
        assert.equal(again.status, 200);
        assert.deepEqual(again.body.result, { n: 4 });
        assert.equal(again.headers.get('x-rs-replayed'), '1', '앞 결과를 돌려줬다는 표시');
        assert.equal(n, 4);
        // R4F-13: 끝난 뒤 잠깐(RS_LATE_KEEP_MS)이 지나 같은 값을 보내면 일부러 다시 보낸 것으로 보고 새로 한다
        process.env.RS_LATE_KEEP_MS = '40';
        const late2 = await j(post(`${base}/v1/ops/send-chat`, { to: ['d@x'], text: '늦음2' }, key));
        assert.equal(late2.status, 504);
        assert.equal(n, 5);
        // 작업이 끝난 뒤 RS_LATE_KEEP_MS(40ms)보다 넉넉히 지나서 보냄. 끝난 때부터 재므로 과정이 멈춰도 사이가 줄지 않음
        await afterEnd();
        await new Promise((r) => setTimeout(r, 80));
        const fresh = await j(post(`${base}/v1/ops/send-chat`, { to: ['d@x'], text: '늦음2' }, key));
        assert.equal(fresh.status, 504, '새로 한 작업(한도 30ms)');
        assert.equal(n, 6, '끝난 지 오래된 같은 값은 새 작업');
        await afterEnd();
      } finally {
        if (saved === undefined) delete process.env.RS_OP_TIMEOUT_MS;
        else process.env.RS_OP_TIMEOUT_MS = saved;
        delete process.env.RS_LATE_KEEP_MS;
      }
    }
  );
});

test('API 버전: 묶을 때 커밋이 없으면 -dev, 첫 화면에 보임(A-19)', async () => {
  assert.match(API_VERSION, /-dev$/);
  await withServer(async (base) => {
    assert.equal((await j(fetch(`${base}/`))).body.version, API_VERSION);
  });
});

test('안내: 선생님용 키로 못 쓰는 작업은 [관리자용 키] 표시(A-25), 설정 화면 코드 안내 문구(R1U-11)', () => {
  const g = guideText('https://x');
  // 2026-12-17부터 안내에는 선생님용 키로 쓸 수 있는 읽기 작업만 싣는다(관리자용 키 작업은 그 키로 GET /v1/ops)
  assert.equal(g.indexOf('[관리자용 키]'), -1);
  OPS.forEach((o) => {
    const listed = g.indexOf(`- ${o.name}:`) >= 0;
    assert.equal(listed, o.level === 'teacher' && TEACHER_KEY_OPS.indexOf(o.name) >= 0 && !o.write, o.name);
  });
  const html = setupHtml(false);
  assert.match(html, /다른 사람이 보내 준 코드/);
  assert.match(html, /인증 앱이나 문자로 하는 확인은 평소대로/);
});

test('지난 학년도 반 보고서 명단은 그해 참여기록 학번·이름으로(C-13)', () => {
  const row = (studentId: string, name: string, activity = '활동1'): ILogRow => ({ studentId, name, activity, when: '', teacher: '', fileName: 'a.hwp', url: '', description: '', areas: '', remark: '', status: '' }) as ILogRow;
  const r = rosterFromLog([row('20103', '가학생'), row('20103', '가학생', '활동2'), row('20101', '나학생'), row('20201', '다른반'), row('', '학번없음'), row('2010', '짧음')], 2, 1);
  assert.deepEqual(r.map((s) => `${s.num}:${s.name}`), ['1:나학생', '3:가학생']);
  const m = reportMatrix(r, [row('20103', '가학생'), row('20101', '나학생', '활동2')]);
  assert.equal(m.notInRoster, 0);
});

test('올리기·연수증 학년도: 지난해·올해·다음 학년도(U-37)', () => {
  assert.deepEqual(writableYears(2026), [2027, 2026, 2025]);
  assert.doesNotThrow(() => checkWritableYear(2027, 2026));
  assert.throws(() => checkWritableYear(2024, 2026), /2025, 2026, 2027/);
});

test('비밀번호 바꾸기 학생 고르기는 acctFound 표시를 잃지 않음(C-6)', () => {
  const roster = [
    { grade: 1, cls: 1, num: 1, name: '가학생', email: 'a@x' },
    { grade: 1, cls: 1, num: 2, name: '나학생', email: 'b@x', acctFound: true }
  ];
  const p = pickStudents(roster, ['전체']);
  assert.equal(p.filter((s) => s.acctFound).length, 1);
});

test('반 명단 계정 찾기: 동시에 5건까지, 실패는 notes에 따로(C-5)', async () => {
  let now = 0;
  let peak = 0;
  const students = Array.from({ length: 12 }, (_, i) => ({ grade: 1, cls: 2, num: i + 1, name: `학생${i + 1}` }));
  const ctx = {
    keyRole: 'teacher',
    access: { admin: false, myClasses: ['1-2'], myHomerooms: ['1-2'] },
    cfg: {},
    data: { settings: {}, students, homerooms: [], settingsLoc: {} },
    graph: {
      findStudentAccount: async (id: string) => {
        now++;
        peak = Math.max(peak, now);
        await new Promise((r) => setTimeout(r, 10));
        now--;
        if (id.endsWith('01')) throw Object.assign(new Error('429'), { status: 429 });
        return id.endsWith('02') ? 's2@x' : undefined;
      }
    }
  } as unknown as ICtx;
  const r = await classRoster(ctx, 1, 2);
  assert.ok(peak <= LOOKUP_LANES, `동시 ${peak}`);
  assert.equal(r.list.length, 12);
  assert.equal(r.list.find((s) => s.num === 2)!.acctFound, true);
  assert.ok(r.notes.some((n) => /1명에서 실패/.test(n)), r.notes.join(' / '));
});

// ── 3회차(API: A-16, R2C-9~20, M-18·19·37·44, R2U-18·23, R1U-19) ──

type Status = Error & { status?: number };
const failsWith = (code: number, re?: RegExp) => (e: Status): boolean => e.status === code && (!re || re.test(e.message));

/** 메모리 속 가짜 드라이브(앱 설정 폴더 'S'). 앱 저장소(PollStore·CircularStore·RoomStore)를 진짜로 돌린다 */
class FakeDrive {
  public files = new Map<string, { id: string; text: string; etag: number }>();
  public folders = new Set<string>();
  public calls: string[] = [];
  public sent: { to: string; html: string; importance?: string }[] = [];
  /** 이미 있는 1:1 대화(recent: 최근 목록에도 보임) */
  public chats: { id: string; userId: string; recent: boolean }[] = [];
  private n = 0;
  constructor(public users: { id: string; displayName: string; mail: string; userPrincipalName: string }[] = []) {}
  public put(path: string, value: unknown): void {
    const parts = path.split('/');
    for (let i = 1; i < parts.length; i++) this.folders.add(parts.slice(0, i).join('/'));
    const prev = this.files.get(path);
    this.files.set(path, { id: prev ? prev.id : `i${++this.n}`, text: typeof value === 'string' ? value : JSON.stringify(value), etag: (prev ? prev.etag : 0) + 1 });
  }
  public json(path: string): Record<string, unknown> | undefined {
    const f = this.files.get(path);
    return f ? JSON.parse(f.text) : undefined;
  }
  private item(path: string): Record<string, unknown> | undefined {
    const f = this.files.get(path);
    const name = path.split('/').pop();
    if (f) return { id: f.id, name, eTag: `"e${f.etag}"`, lastModifiedDateTime: '2026-12-01T00:00:00Z', file: {} };
    if (this.folders.has(path)) return { id: `dir:${path}`, name, folder: {}, webUrl: `https://x/${encodeURI(path)}` };
    return undefined;
  }
  private pathOfId(id: string): string | undefined {
    if (id.startsWith('dir:')) return id.slice(4);
    for (const [p, f] of this.files) if (f.id === id) return p;
    return undefined;
  }
  public async getItemByPath(_d: string, path: string): Promise<unknown> {
    return this.item(path);
  }
  public async listChildren(_d: string, id: string): Promise<unknown[]> {
    const dir = this.pathOfId(id) as string;
    this.calls.push(`list ${dir}`);
    const kids = new Set<string>();
    for (const p of [...this.files.keys(), ...this.folders]) if (p.startsWith(`${dir}/`) && p.slice(dir.length + 1).indexOf('/') < 0) kids.add(p);
    return [...kids].map((p) => this.item(p));
  }
  public async downloadItem(it: { id: string }): Promise<ArrayBuffer> {
    const p = this.pathOfId(it.id) as string;
    this.calls.push(`read ${p}`);
    return new TextEncoder().encode(this.files.get(p)!.text).buffer as ArrayBuffer;
  }
  public async download(_d: string, path: string): Promise<ArrayBuffer> {
    const f = this.files.get(path);
    if (!f) throw Object.assign(new Error('itemNotFound'), { status: 404 });
    return new TextEncoder().encode(f.text).buffer as ArrayBuffer;
  }
  public async upload(_d: string, path: string, buf: ArrayBuffer, mode?: string): Promise<unknown> {
    if (mode === 'fail' && this.files.has(path)) throw Object.assign(new Error('nameAlreadyExists'), { status: 409 });
    this.calls.push(`write ${path}`);
    this.put(path, new TextDecoder().decode(buf));
    return this.item(path);
  }
  public async call<T>(method: string, url: string, body?: unknown, headers?: Record<string, string>): Promise<T> {
    this.calls.push(`${method} ${url}`);
    const m = /^\/drives\/[^/]+\/items\/([^/]+)\/content$/.exec(url);
    if (method === 'PUT' && m) {
      const p = this.pathOfId(m[1]) as string;
      const f = this.files.get(p)!;
      if (headers && headers['If-Match'] && headers['If-Match'] !== `"e${f.etag}"`) throw Object.assign(new Error('changed'), { status: 412 });
      this.put(p, new TextDecoder().decode(body as ArrayBuffer));
      return this.item(p) as T;
    }
    if (method === 'GET' && url.startsWith('/me/chats'))
      return { value: this.chats.filter((c) => c.recent).map((c) => ({ id: c.id, chatType: 'oneOnOne', members: [{ userId: 'me-id' }, { userId: c.userId }] })) } as T;
    if (method === 'GET' && url.startsWith('/chats/')) {
      if (url.indexOf('/messages') >= 0) return { value: [] } as T;
      const id = decodeURIComponent(url.slice('/chats/'.length));
      if (this.chats.some((c) => c.id === id)) return { id, chatType: 'oneOnOne' } as T;
      throw Object.assign(new Error('NotFound'), { status: 404 });
    }
    throw new Error(`흉내 내지 않은 요청: ${method} ${url}`);
  }
  public async listGroupUsers(): Promise<unknown[]> {
    return this.users;
  }
  public async sendOneOnOne(_me: string, to: string, html: string, _a?: unknown, importance?: string): Promise<void> {
    if (to === 'fail-id') throw Object.assign(new Error('Forbidden: chat blocked by policy'), { status: 403 });
    this.sent.push({ to, html, importance });
  }
  public async findUser(email?: string): Promise<{ id: string } | undefined> {
    const u = this.users.find((x) => x.mail === email);
    return u ? { id: u.id } : undefined;
  }
}

const person = (id: string, displayName: string, mail: string): { id: string; displayName: string; mail: string; userPrincipalName: string } => ({ id, displayName, mail, userPrincipalName: mail });
let fakeGroup = 0;
/** 가짜 드라이브 위의 작업 문맥(나: me@x.kr). 선생님 명단은 묶음마다 다른 그룹 주소로(명단 기억이 섞이지 않게) */
function driveCtx(drive: FakeDrive, o: { admin?: boolean; keyRole?: 'admin' | 'teacher'; settings?: Record<string, unknown> } = {}): ICtx {
  return {
    keyRole: o.keyRole || 'teacher',
    graph: drive,
    cfg: {},
    data: {
      me: { id: 'me-id', displayName: '가상나', mail: 'me@x.kr', userPrincipalName: 'me@x.kr' },
      settings: { teacherSource: { groups: [{ mail: `g${++fakeGroup}@x.kr` }] }, ...(o.settings || {}) },
      settingsLoc: { driveId: 'd', path: 'S' },
      students: [],
      homerooms: []
    },
    myName: '가상나',
    myEmail: 'me@x.kr',
    access: { admin: !!o.admin, myClasses: [], myHomerooms: [], classChange: false, duty: false, m365: false, training: false }
  } as unknown as ICtx;
}
const runOp = (name: string, ctx: ICtx, args: Record<string, unknown> = {}): Promise<unknown> => findOp(name)!.run(ctx, args);
/** 오늘부터 8일 넘게 뒤의 평일(YYYY-MM-DD, 한국 시각) */
function laterWeekday(): string {
  const d = new Date(`${isoDate()}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + 8);
  while (d.getUTCDay() === 0 || d.getUTCDay() === 6) d.setUTCDate(d.getUTCDate() + 1);
  return d.toISOString().slice(0, 10);
}
const mondayIso = (day: string): string => {
  const d = new Date(`${day}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
  return d.toISOString().slice(0, 10);
};

test('오류 글: ApiError·앱 한국어는 그대로, 저장소 속사정·영어 원문·TypeError는 쉬운 말(R2U-18·R1U-19)', () => {
  assert.equal(publicError(Object.assign(new Error('그 칸에 예약이 없습니다.'), { status: 404 })), '그 칸에 예약이 없습니다.');
  assert.equal(publicError(storeError('저장소가 버전 표시(ETag)를 주지 않았습니다.')), GENERIC_ERROR);
  assert.equal(publicError(new TypeError("Cannot read properties of undefined (reading 'id')")), GENERIC_ERROR);
  assert.equal(publicError(new Error('boom'), '보내지 못했습니다.'), '보내지 못했습니다.');
  const busy = publicError(Object.assign(new Error('Request failed with status 429'), { status: 429 }));
  assert.doesNotMatch(busy, /Request failed/);
  assert.match(busy, /[가-힣]/);
});

test('서버: 키 만들기 끝 화면·작업의 내부 오류는 원문 대신 쉬운 말, 명단 거절 같은 안내는 그대로(R1U-19·R2U-18)', async () => {
  let boom: Error = storeError('저장소에 쓰지 못했습니다(503).');
  await serve(
    {
      redeemCode: async () => ({ access_token: 'x.e30.y', refresh_token: 'rt', expires_in: 3600 }),
      checkCreator: async () => {
        throw boom;
      },
      runOp: async () => {
        throw new TypeError('x is not a function');
      }
    },
    async (base, book) => {
      const p = await browserLogin(base);
      assert.equal(p.key, undefined);
      assert.match(p.html, /키를 만들지 못했습니다\. 잠시 뒤에 처음부터 다시 해 주세요\./);
      assert.doesNotMatch(p.html, /503|저장소에 쓰지/);
      boom = Object.assign(new Error('앱 선생님 명단에 있는 계정만 키를 만들 수 있습니다.'), { status: 403 });
      const q = await browserLogin(base);
      assert.match(q.html, /명단에 있는 계정만/);
      const { key } = await book.create({ role: 'teacher', email: 'me@x', name: '가상선생', refreshToken: 'rt' });
      const r = await getOp(base, key, 'meals');
      assert.equal(r.status, 500);
      assert.equal(r.body.error, GENERIC_ERROR);
    }
  );
});

test('앱 자료: 사람별로 기억해 번갈아 와도 다시 읽지 않고, 바뀐 분의 개인 상태만 맞추며, 기능 끄기는 1분 안에 반영(A-16)', async () => {
  const realNow = Date.now;
  let now = 5_000_000;
  Date.now = () => now;
  const loads: string[] = [];
  const reinits: string[] = [];
  let peeks = 0;
  let current = 'a';
  let features: Record<string, unknown> = { rooms: { mode: 'all' } };
  const dataOf = (who: string): IAppData =>
    ({ settings: { features }, students: [], homerooms: [], settingsLoc: {}, me: { id: who, displayName: who, userPrincipalName: `${who}@x`, mail: `${who}@x` } }) as unknown as IAppData;
  const parts = {
    load: async (): Promise<IAppData> => {
      loads.push(current);
      return dataOf(current);
    },
    peek: async (): Promise<IAppData['settings']> => {
      peeks++;
      return { features } as unknown as IAppData['settings'];
    },
    reinit: async (_g: unknown, d: IAppData): Promise<void> => {
      reinits.push(d.me.id);
    }
  };
  const ctxOf = (who: string): Promise<ICtx> => {
    current = who;
    return buildCtx('teacher', who, { getToken: async () => 't' } as never, {} as IAppConfig, parts);
  };
  try {
    forgetAppData();
    await ctxOf('a');
    await ctxOf('b');
    await ctxOf('a');
    await ctxOf('b');
    assert.deepEqual(loads, ['a', 'b'], '두 분이 번갈아 와도 한 번씩만 읽음');
    assert.deepEqual(reinits, ['a', 'b'], '꺼낼 때 그분의 개인 설정·사용 기록 이름을 맞춤');
    now += 30_000;
    await ctxOf('b');
    assert.equal(peeks, 0, '1분 안에는 설정 파일을 다시 보지 않음');
    features = { rooms: { mode: 'admin' } };
    now += SETTINGS_CHECK_MS;
    const c = await ctxOf('b');
    assert.equal(peeks, 1);
    assert.deepEqual(loads, ['a', 'b', 'b'], '기능 설정이 바뀌어 다시 읽음');
    assert.equal(featureOpen(c, 'rooms'), false);
    now += SETTINGS_CHECK_MS + 1;
    await ctxOf('b');
    assert.equal(peeks, 2);
    assert.equal(loads.length, 3, '설정이 그대로면 다시 읽지 않음');
  } finally {
    Date.now = realNow;
    forgetAppData();
  }
});

test('권한: 메일과 로그인 이름(UPN)이 다른 M365·연수 담당자도 API에서 담당자로(R2C-15)', async () => {
  try {
    forgetAppData();
    const data = {
      settings: { m365: { managers: [{ name: '가상', email: 'upn@x' }] }, training: { depts: { d1: { name: '교무' } }, managers: { d1: [{ name: '가상', email: 'upn@x' }] } } },
      students: [],
      homerooms: [],
      settingsLoc: {},
      me: { id: 'u', displayName: '가상', mail: 'mail@x', userPrincipalName: 'upn@x' }
    } as unknown as IAppData;
    const parts = { load: async (): Promise<IAppData> => data, peek: async () => undefined, reinit: async () => undefined };
    const c = await buildCtx('teacher', 'r2c15', { getToken: async () => 't' } as never, {} as IAppConfig, parts);
    assert.equal(c.myEmail, 'mail@x');
    assert.equal(c.access.m365, true);
    assert.equal(c.access.training, true);
  } finally {
    forgetAppData();
  }
});

test('키 맞추기(fix): 파일 목록을 읽은 뒤 새로 만든 키를 빈 줄로 보고 빼지 않음(R2C-10)', async () => {
  const st = store();
  const tok = tk();
  const plain = new KeyBook(st, tok);
  await plain.create({ role: 'teacher', email: 'old@x', name: '예전선생', refreshToken: 'rt' });
  let made: { key: string; info: { id: string } } | undefined;
  const racing: IStore = {
    get: (n) => st.get(n),
    put: (n, t) => st.put(n, t),
    remove: (n) => st.remove(n),
    getTagged: (n) => st.getTagged(n),
    putIf: (n, t, e) => st.putIf(n, t, e),
    list: async (p) => {
      const r = await st.list(p);
      // 목록을 읽은 바로 뒤에 다른 요청이 키를 만듦(기록 → 목록 순서)
      if (!made) made = await plain.create({ role: 'teacher', email: 'new@x', name: '새선생', refreshToken: 'rt' });
      return r;
    }
  };
  const r = await new KeyBook(racing, tok).reconcile(true);
  assert.deepEqual(r.dangling, []);
  assert.ok((await plain.list()).some((k) => k.id === made!.info.id), '새 키가 목록에 남음');
  assert.ok(await plain.find(made!.key));
});

test('내 키 보기: 메일과 로그인 이름이 다른 분도 oid 없는 옛 키를 찾되, oid를 채우지 않고 예전 키로 표시(R2C-11·R3C-14)', async () => {
  const book = new KeyBook(store(), tk());
  const old = await book.create({ role: 'teacher', email: 'mail@x', name: '가상', refreshToken: 'rt' });
  await book.create({ role: 'teacher', email: 'other@x', name: '다른분', refreshToken: 'rt' });
  const fresh = await book.create({ role: 'teacher', email: 'mail@x', name: '가상', oid: 'oid-9', refreshToken: 'rt' });
  assert.deepEqual((await book.ownedBy({ email: 'upn@x', oid: 'oid-9' })).map((k) => k.id), [fresh.info.id], '로그인 이름만으로는 옛 키를 못 찾음');
  const mine = await book.ownedBy({ email: 'upn@x', oid: 'oid-9', aliases: ['upn@x', 'mail@x'] });
  assert.deepEqual(mine.map((k) => k.id).sort(), [old.info.id, fresh.info.id].sort());
  assert.equal(mine.find((k) => k.id === old.info.id)!.legacy, true, '옛 키는 예전 키로 표시');
  assert.equal(mine.find((k) => k.id === fresh.info.id)!.legacy, undefined);
  // 찾았다고 oid를 적지 않는다: 그 메일이 나중에 다른 분께 배정돼도 먼저 들어온 분이 키를 넘겨받지 않게(R3C-14)
  assert.equal((await book.list()).find((k) => k.id === old.info.id)!.oid, undefined, '목록에 oid를 채우지 않음');
  assert.equal((await book.find(old.key))!.record.oid, undefined, '기록에도 oid를 채우지 않음');
  // 같은 메일을 다시 배정받은 다른 분(oid가 다름): oid가 있는 키는 못 보고, 옛 키만 '예전 키'로 봄(넘겨받지는 않음)
  const other = await book.ownedBy({ email: 'mail@x', oid: 'oid-other' });
  assert.deepEqual(other.map((k) => k.id), [old.info.id]);
  assert.equal(other[0].legacy, true);
  assert.equal((await book.find(old.key))!.record.oid, undefined, '먼저 찾은 분의 oid가 찍히지 않음');
  // 처음 찾은 분도 여전히 볼 수 있다(넘겨받지 않았으므로)
  assert.ok((await book.ownedBy({ email: 'mail@x', oid: 'oid-9' })).some((k) => k.id === old.info.id));
});

test('OAuth 코드: 쓴 표시는 지우지 않아, 코드 파일이 늦게 지워져도 같은 코드로 키를 하나 더 받지 못함(R2C-9)', async () => {
  const st = store();
  // 코드 파일 지우기가 늦는(또는 실패한) 저장소
  const slow: IStore = {
    get: (n) => st.get(n),
    put: (n, t) => st.put(n, t),
    remove: async (n) => (/^oauth-codes\/[^/]+(?<!\.used)\.json$/.test(n) ? undefined : st.remove(n)),
    getTagged: (n) => st.getTagged(n),
    putIf: (n, t, e) => st.putIf(n, t, e),
    list: (p) => st.list(p)
  };
  const key = tk();
  const srv = createServer({ store: slow, tokenKey: key, auth: { tenantId: 't', clientId: 'c' }, hooks: realPathHooks({ admin: false, roster: true }) });
  await new Promise<void>((r) => srv.listen(0, '127.0.0.1', r));
  try {
    const base = `http://127.0.0.1:${(srv.address() as AddressInfo).port}`;
    // connectFlow 안에서 같은 코드를 두 번 바꾸고, 두 번째는 invalid_grant인지 확인한다
    const f = await connectFlow(base, 'teacher');
    assert.ok(f.token);
    assert.ok(await st.get(`oauth-codes/${f.code}.json`), '코드 파일은 아직 남아 있음(지우기가 늦음)');
    assert.ok(await st.get(`oauth-codes/${f.code}.used.json`), "'썼음' 표시가 남음");
    assert.equal((await new KeyBook(st, key).list()).length, 1, '키는 하나만');
  } finally {
    srv.close();
  }
});

test('Blob 조건부 쓰기: 다시 시도한 끝의 409라도 지금 내용이 내가 쓴 것이면 성공, 남의 것이면 실패(R2C-9)', async () => {
  const realFetch = globalThis.fetch;
  const fake = (other?: string): typeof fetch => {
    let puts = 0;
    let stored: string | undefined;
    return (async (u: string, init: { method: string; body?: Uint8Array }) => {
      if (init.method === 'PUT' && String(u).indexOf('restype=container') >= 0) return new Response('', { status: 201 });
      if (init.method === 'PUT') {
        puts++;
        if (puts === 1) {
          if (!other) stored = Buffer.from(init.body as Uint8Array).toString('utf8');
          // 저장은 됐지만(또는 남이 먼저 씀) 응답이 끊김
          throw new Error('socket hang up');
        }
        return new Response('', { status: 409 });
      }
      const text = other || stored;
      return text === undefined ? new Response('', { status: 404 }) : new Response(text, { status: 200, headers: { etag: '"1"' } });
    }) as unknown as typeof fetch;
  };
  try {
    globalThis.fetch = fake();
    assert.equal(await new BlobStore('acct', 'c', Buffer.from('k').toString('base64')).putIf('oauth-codes/a.used.json', 'mine-123', null), true);
    globalThis.fetch = fake('someone-else');
    assert.equal(await new BlobStore('acct', 'c', Buffer.from('k').toString('base64')).putIf('oauth-codes/b.used.json', 'mine-456', null), false);
  } finally {
    globalThis.fetch = realFetch;
  }
});

test('투표 보기가 없으면 이상한 범위 안내 대신 까닭(R2C-19)', () => {
  assert.throws(() => choiceArgs({ c: [0] }, 'c', 0, false), failsWith(409, /보기가 없습니다/));
});

test('투표 id 모양 확인(M-37, 회람은 2026-12-17에 API에서 뺌)', async () => {
  assert.ok(ITEM_ID_RE.test('20261214-093005-kim.a-x7k'));
  for (const bad of ['../설정', '20261214-093005-a/../../b', 'x', '20261214-093005-..', '20261214-093005-a%2F'])
    await assert.rejects(runOp('poll-vote', driveCtx(new FakeDrive()), { id: bad, choices: [0] }), failsWith(400, /id 모양이 아닙니다/), bad);
});

test('투표 목록: 남의 투표가 많아도 내 것을 찾고, 내 응답·결과(볼 수 있을 때만)를 채움(polls, M-6·M-10)', async () => {
  const d = new FakeDrive();
  const poll = (id: string, to: string[], extra: Record<string, unknown> = {}): void =>
    d.put(`S/투표/${id}/투표.json`, { id, question: id, options: ['가', '나'], multi: false, anonymous: false, showResults: false, by: '김', byEmail: 'kim@x.kr', byId: 'k', at: '', to: to.map((e) => ({ name: e, email: e })), ...extra });
  for (let i = 0; i < 30; i++) poll(`20261214-1000${String(i).padStart(2, '0')}-kim`, ['other@x.kr']);
  poll('20261201-090000-kim', ['me@x.kr', 'other@x.kr'], { showResults: true });
  poll('20261130-090000-kim', ['me@x.kr']);
  d.put('S/투표/20261201-090000-kim/응답 me@x.kr.json', { email: 'me@x.kr', choices: [1], at: '' });
  d.put('S/투표/20261201-090000-kim/응답 other@x.kr.json', { email: 'other@x.kr', choices: [1], at: '' });
  d.put('S/투표/20261130-090000-kim/응답 me@x.kr.json', { email: 'me@x.kr', choices: [0], at: '' });
  const r = (await runOp('polls', driveCtx(d), { limit: 5 })) as { id: string; voted: boolean; myChoices?: number[]; tally?: { counts: number[] } }[];
  assert.deepEqual(r.map((x) => x.id), ['20261201-090000-kim', '20261130-090000-kim']);
  assert.deepEqual(r[0].myChoices, [1], '내가 고른 보기');
  assert.deepEqual(r[0].tally!.counts, [0, 2], '결과 공개 투표에 응답했으면 결과');
  assert.deepEqual(r[1].myChoices, [0]);
  assert.equal(r[1].tally, undefined, '결과를 공개하지 않은 투표는 결과 없음');
  assert.equal(d.calls.indexOf('read S/투표/20261130-090000-kim/응답 me@x.kr.json') >= 0, true);
});

test('채팅 보내기: 같은 분 한 번만, 나 자신은 빼고, "true"도 중요 표시, 크기는 보내기 전에, 실패 까닭은 쉬운 말(M-18)', async () => {
  const users = [person('me-id', '가상나', 'me@x.kr'), person('u-kim', '김가상', 'kim@x.kr'), person('fail-id', '박가상', 'park@x.kr')];
  const d = new FakeDrive(users);
  const r = (await runOp('send-chat', driveCtx(d), { to: ['kim@x.kr', '김가상', 'me@x.kr'], text: '안녕\n하세요', important: 'true' })) as { sent: string[]; failed: unknown[]; note?: string };
  assert.equal(d.sent.length, 1);
  assert.equal(d.sent[0].to, 'u-kim');
  assert.equal(d.sent[0].importance, 'high');
  assert.equal(d.sent[0].html, '안녕<br>하세요');
  assert.match(String(r.note), /나 자신/);
  await assert.rejects(runOp('send-chat', driveCtx(d), { to: ['me@x.kr'], text: '메모' }), failsWith(400, /나 자신에게는/));
  await assert.rejects(runOp('send-chat', driveCtx(d), { to: ['kim@x.kr'], text: '가'.repeat(60000) }), failsWith(413, /너무 깁니다/));
  assert.equal(d.sent.length, 1, '너무 긴 글은 아무에게도 보내지 않음');
  const f = (await runOp('send-chat', driveCtx(d), { to: ['park@x.kr'], text: '안녕' })) as { failed: { to: string; error: string }[] };
  assert.equal(f.failed.length, 1);
  assert.doesNotMatch(f.failed[0].error, /Forbidden|policy/);
  assert.match(f.failed[0].error, /[가-힣]/);
});

test('채팅 읽기 작업은 API에 없음(2026-12-17 개인정보 줄이기)', () => {
  assert.equal(findOp('chat-messages'), undefined);
  assert.equal(findOp('chats-recent'), undefined);
});

test('특별실: 예약에 계정 id를 남기고, 내 예약은 폴더 목록 한 번으로, 남의 예약 취소는 관리자용 키+관리자만·예약한 분께 알림(R2C-20)', async () => {
  const day = laterWeekday();
  const week = mondayIso(day);
  const rooms = { list: [{ id: 'r1', name: '과학실' }, { id: 'r2', name: '숨은방', hidden: true }] };
  const users = [person('me-id', '가상나', 'me@x.kr'), person('u-kim', '김가상', 'kim@x.kr')];
  const d = new FakeDrive(users);
  const ctx = driveCtx(d, { settings: { rooms } });
  await runOp('room-book', ctx, { room: 'r1', date: day, period: 2, what: '실험' });
  const slot = (d.json(`S/특별실 예약/r1/${week}.json`) as { slots: Record<string, { byId?: string; byEmail: string }> }).slots;
  assert.equal(Object.values(slot)[0].byId, 'me-id');
  await assert.rejects(runOp('room-book', ctx, { room: 'r2', date: day, period: 2, what: '실험' }), /숨긴 특별실/);
  await assert.rejects(runOp('room-book', ctx, { room: 'r1', date: day, period: 99, what: '실험' }), failsWith(400));
  // 김가상 선생님 예약
  const kimKey = Object.keys(slot)[0].replace(/2$/, '3');
  d.put(`S/특별실 예약/r1/${week}.json`, { room: 'r1', week, slots: { ...slot, [kimKey]: { by: '김가상', byEmail: 'kim@x.kr', byId: 'u-kim', what: '수업', at: '2026-12-01T00:00:00Z' } } });
  d.calls.length = 0;
  const mine = (await runOp('room-mine', ctx)) as { bookings: { room: string; period: number }[] };
  assert.deepEqual(mine.bookings.map((b) => `${b.room}-${b.period}`), ['r1-2'], '내 예약만');
  assert.deepEqual(d.calls.filter((c) => c.startsWith('list ')), ['list S/특별실 예약/r1'], '예약 폴더가 있는 특별실마다 목록 한 번');
  assert.deepEqual(d.calls.filter((c) => c.startsWith('read ')), [`read S/특별실 예약/r1/${week}.json`], '있는 주 파일만 읽음');
  await assert.rejects(runOp('room-cancel', ctx, { room: 'r1', date: day, period: 3 }), failsWith(403, /내 예약만/));
  await assert.rejects(runOp('room-cancel', driveCtx(d, { settings: { rooms }, admin: true }), { room: 'r1', date: day, period: 3 }), failsWith(403, /관리자용 키로만/));
  const done = (await runOp('room-cancel', driveCtx(d, { settings: { rooms }, admin: true, keyRole: 'admin' }), { room: 'r1', date: day, period: 3, reason: '행사' })) as { removed: boolean; notified: boolean };
  assert.equal(done.removed, true);
  assert.equal(done.notified, true);
  assert.equal(d.sent.length, 1);
  assert.equal(d.sent[0].to, 'u-kim');
  const mineCancel = (await runOp('room-cancel', ctx, { room: 'r1', date: day, period: 2 })) as { removed: boolean; notified: boolean };
  assert.equal(mineCancel.removed, true);
  assert.equal(mineCancel.notified, false);
  assert.deepEqual((d.json(`S/특별실 예약/r1/${week}.json`) as { slots: object }).slots, {});
});

test('키 화면 글: 연결이 끊겼을 때 영어 원문 대신 쉬운 말, 지울 키를 이름표와 만든 날로(R2U-23)', () => {
  const html = setupHtml(false);
  assert.match(html, /서버에 연결하지 못했습니다/);
  assert.doesNotMatch(html, /'[^']*: '\s*\+\s*e\b/);
  const done = setupDoneHtml(false, { manage: 'm1' });
  assert.match(done, /서버에 연결하지 못했습니다/);
  assert.match(done, /만든 날/);
  assert.doesNotMatch(done, /'[^']*: '\s*\+\s*e\b/);
});

// ── 4회차(API 캐시·한도·키·웹 로그인) ──

test('앱 자료: 1분 확인은 누구의 요청이든 모든 분의 옛 자료를 버리고, 권한 명단 판(담당자 빼기)도 본다(R3C-4·R3F-10)', async () => {
  const realNow = Date.now;
  let now = 9_000_000;
  Date.now = () => now;
  const loads: string[] = [];
  let current = 'a';
  let features: Record<string, unknown> = { rooms: { mode: 'all' } };
  let tag = 'e:1';
  let tagReads = 0;
  const dataOf = (who: string): IAppData =>
    ({ settings: { features }, students: [], homerooms: [], settingsLoc: { driveId: 'd' }, me: { id: who, displayName: who, userPrincipalName: `${who}@x`, mail: `${who}@x` } }) as unknown as IAppData;
  const parts = {
    load: async (): Promise<IAppData> => {
      loads.push(current);
      // c를 읽는 사이 권한 명단이 바뀜(읽기 전에 본 판으로 적혀 다음 확인에서 버려져야 함)
      if (current === 'c') tag = 'e:3';
      return dataOf(current);
    },
    peek: async (): Promise<IAppData['settings']> => ({ features }) as unknown as IAppData['settings'],
    reinit: async (): Promise<void> => undefined,
    roleTag: async (): Promise<string> => {
      tagReads++;
      return tag;
    }
  };
  const ctxOf = (who: string): Promise<ICtx> => {
    current = who;
    return buildCtx('teacher', who, { getToken: async () => 't' } as never, {} as IAppConfig, parts);
  };
  try {
    forgetAppData();
    await ctxOf('a');
    await ctxOf('b');
    assert.deepEqual(loads, ['a', 'b']);
    // 담당자에서 뺌: 설정 파일은 그대로이고 권한 명단 판만 바뀜
    tag = 'e:2';
    now += SETTINGS_CHECK_MS + 1;
    await ctxOf('b');
    assert.deepEqual(loads, ['a', 'b', 'b'], '권한 명단이 바뀌어 다시 읽음');
    // a의 옛 자료도 함께 버려졌다(전에는 a 자신의 요청이 확인할 때까지 최대 10분 남았음)
    now += 1000;
    await ctxOf('a');
    assert.deepEqual(loads, ['a', 'b', 'b', 'a'], 'b의 요청이 본 변화로 a의 자료도 다시 읽음');
    await ctxOf('a');
    await ctxOf('b');
    assert.equal(loads.length, 4, '그대로면 다시 읽지 않음');
    // 기능을 끔: b의 요청이 확인해도 a 것까지 버림
    features = { rooms: { mode: 'admin' } };
    now += SETTINGS_CHECK_MS + 1;
    await ctxOf('b');
    const ca = await ctxOf('a');
    assert.deepEqual(loads.slice(4), ['b', 'a']);
    assert.equal(featureOpen(ca, 'rooms'), false, 'a에게도 꺼진 기능');
    // 읽는 사이 명단이 바뀐 c: 읽기 전 판으로 적혀, 다음 확인에서 다시 읽는다
    await ctxOf('c');
    assert.equal(loads[loads.length - 1], 'c');
    const n = loads.length;
    now += SETTINGS_CHECK_MS + 1;
    await ctxOf('c');
    assert.equal(loads.length, n + 1, '읽는 사이 바뀐 명단을 다음 확인에서 잡음');
    assert.ok(tagReads > 0);
  } finally {
    Date.now = realNow;
    forgetAppData();
  }
});

test('앱 자료: 권한 명단 판을 못 읽어도 요청마다 다시 읽지 않음, 표시값은 누구나 쓰는 칸(요청·고친 기록)을 빼고 봄(R3C-4)', async () => {
  const realNow = Date.now;
  let now = 12_000_000;
  Date.now = () => now;
  let loads = 0;
  const data = { settings: { features: {} }, students: [], homerooms: [], settingsLoc: { driveId: 'd' }, me: { id: 'u', displayName: 'u', mail: 'u@x' } } as unknown as IAppData;
  const parts = {
    load: async (): Promise<IAppData> => {
      loads++;
      return data;
    },
    peek: async (): Promise<IAppData['settings']> => data.settings,
    reinit: async (): Promise<void> => undefined,
    roleTag: async (): Promise<string> => {
      throw new Error('잠깐 못 읽음');
    }
  };
  try {
    forgetAppData();
    await buildCtx('teacher', 'u', { getToken: async () => 't' } as never, {} as IAppConfig, parts);
    now += 1000;
    await buildCtx('teacher', 'u', { getToken: async () => 't' } as never, {} as IAppConfig, parts);
    now += SETTINGS_CHECK_MS + 1;
    await buildCtx('teacher', 'u', { getToken: async () => 't' } as never, {} as IAppConfig, parts);
    assert.equal(loads, 1);
  } finally {
    Date.now = realNow;
    forgetAppData();
  }
  const base = { features: { rooms: { mode: 'all' } } } as unknown as IAppData['settings'];
  assert.equal(settingsMark({ ...base, roleRequests: [{ by: 'x' }], changes: { a: { by: 'x', at: 't' } } } as never, 'e:1'), settingsMark(base, 'e:1'));
  assert.notEqual(settingsMark(base, 'e:1'), settingsMark(base, 'e:2'), '권한 명단 판이 다르면 다름');
  assert.notEqual(settingsMark(base, 'e:1'), settingsMark({ ...base, deptGroups: [] } as never, 'e:1'), '부서 같은 권한 칸이 바뀌면 다름');
  // R4F-14: 누가·언제 고쳤는지, 타일 순서, 화면 안내 글만 바뀐 저장은 캐시를 비우지 않음
  assert.equal(settingsMark({ ...base, updatedAt: '2026-12-15T01:00:00Z', updatedBy: '가상관리자', featureOrder: ['rooms'], texts: {} } as never, 'e:1'), settingsMark(base, 'e:1'));
});

test('Graph 한도: API는 작업 시간 한도(200초)·앞단(230초) 안에 끝나는 짧은 한도를 쓴다(R3C-5·R3F-7)', async () => {
  const L = API_GRAPH_LIMITS;
  assert.ok(L.requestMs <= 60_000);
  assert.ok(L.maxWaitSec <= 30);
  assert.ok(L.throttleBudgetSec <= 90);
  // 호출 하나가 가장 오래 걸리는 경우(요청 과다 대기 합 + 마지막 시도의 응답 기다림)도 200초보다 짧다
  assert.ok(L.throttleBudgetSec * 1000 + L.requestMs < 200_000);
  try {
    forgetAppData();
    const data = { settings: {}, students: [], homerooms: [], settingsLoc: {}, me: { id: 'u', displayName: 'u' } } as unknown as IAppData;
    const c = await buildCtx('teacher', 'lim', { getToken: async () => 't' } as never, {} as IAppConfig, { load: async () => data, peek: async () => undefined, reinit: async () => undefined });
    assert.deepEqual(c.graph.limits, API_GRAPH_LIMITS);
  } finally {
    forgetAppData();
  }
});

test('읽기 작업 시간 한도: 한도가 지나면 다음 Graph 호출부터 멈추고, 쓰기·작업 밖에서는 멈추지 않음(R3F-7)', async () => {
  const realNow = Date.now;
  const realFetch = globalThis.fetch;
  let now = 1_000;
  Date.now = () => now;
  let fetched = 0;
  // 진짜 Microsoft로 나가지 않게
  globalThis.fetch = (async () => {
    fetched++;
    throw new Error('시험에서는 보내지 않음');
  }) as typeof fetch;
  const t = deadlineTokens({ getToken: async () => 't', getTokenFor: async () => 'f', getTokenSilentFor: async () => 's' });
  const is504 = (e: unknown): boolean => (e as { status?: number }).status === 504 && (e as Error).message === READ_LATE_MSG;
  try {
    assert.equal(await withOpDeadline(now + 100, async () => t.getToken('x')), 't');
    // 줄에서 기다리다 이미 넘긴 작업은 시작하지 않음
    let ran = false;
    await assert.rejects(
      withOpDeadline(now - 1, async () => {
        ran = true;
      }),
      is504
    );
    assert.equal(ran, false);
    // 작업 중에 한도가 지나면 다음 토큰(= 다음 Graph 호출)에서 멈춤
    await assert.rejects(
      withOpDeadline(now + 100, async () => {
        now += 200;
        await t.getTokenFor!(['x']);
      }),
      is504
    );
    await assert.rejects(
      withOpDeadline(now + 100, async () => {
        now += 200;
        // 앱 서비스가 앞 요청에서 들고 있는 Graph도 지금 작업의 한도를 본다
        const g = new (await import('../../src/webparts/reportSorter/services/graph')).Graph(t);
        await g.call('GET', '/me');
      }),
      is504
    );
    assert.equal(fetched, 0, '한도가 지난 뒤에는 Microsoft로 보내지 않음');
    // 쓰기 작업(한도 없음)과 작업 밖
    assert.equal(
      await withOpDeadline(undefined, async () => {
        now += 1e9;
        return t.getTokenSilentFor!(['x']);
      }),
      's'
    );
    assert.equal(await t.getToken('x'), 't');
  } finally {
    Date.now = realNow;
    globalThis.fetch = realFetch;
  }
});

test('작업 시간 한도는 작업마다: 앞 작업이 남긴 백그라운드 저장은 다른 작업의 한도에 걸리지 않음(R4C-7)', async () => {
  const realNow = Date.now;
  let now = 1_000;
  Date.now = () => now;
  const t = deadlineTokens({ getToken: async () => 't' });
  const is504 = (e: unknown): boolean => (e as { status?: number }).status === 504;
  try {
    // 쓰기 작업(한도 없음)과 끝난 읽기 작업이 걸어 둔 저장(타이머·then)
    let go!: () => void;
    const gate = new Promise<void>((r) => (go = r));
    let fromWrite!: Promise<string>;
    let fromRead!: Promise<string>;
    await withOpDeadline(undefined, async () => {
      fromWrite = gate.then(() => t.getToken('w'));
    });
    await withOpDeadline(now + 100, async () => {
      fromRead = gate.then(() => t.getToken('r'));
    });
    // 다른 읽기 작업이 한도를 넘긴 도중에 그 저장들이 돈다
    await assert.rejects(
      withOpDeadline(now + 100, async () => {
        now += 200;
        go();
        assert.equal(await fromWrite, 't', '쓰기 작업이 남긴 저장은 한도 없음');
        assert.equal(await fromRead, 't', '끝난 작업의 저장은 한도가 풀림');
        await t.getToken('x');
      }),
      is504
    );
    // 한도를 넘긴 그 작업 안의 다음 호출은 여전히 멈춤(위 rejects), 작업 밖은 늘 됨
    assert.equal(await t.getToken('y'), 't');
  } finally {
    Date.now = realNow;
  }
});

test('진짜 작업 경로: 줄에서 기다리다 시간 한도를 넘긴 읽기는 하지 않고 504(R3F-7)', async () => {
  const state = { admin: false, roster: true };
  const hooks = realPathHooks(state);
  let ctxCalls = 0;
  const inner = hooks.ctxFor!;
  hooks.ctxFor = async (role, who, tokens) => {
    ctxCalls++;
    await new Promise((r) => setTimeout(r, 120));
    return inner(role, who, tokens);
  };
  const saved = process.env.RS_OP_TIMEOUT_MS;
  await serve(hooks, async (base) => {
    const t = String((await browserLogin(base, { label: '피클' })).key);
    process.env.RS_OP_TIMEOUT_MS = '60';
    try {
      const [a, b] = await Promise.all([getOp(base, t, 'me'), getOp(base, t, 'me')]);
      assert.equal(a.status, 504);
      assert.equal(b.status, 504);
      // 앞 요청이 끝난 뒤 뒤 요청은 이미 한도가 지나 시작하지 않음
      await new Promise((r) => setTimeout(r, 200));
      assert.equal(ctxCalls, 1, '줄에서 한도를 넘긴 읽기는 앱 자료를 읽지 않음');
    } finally {
      if (saved === undefined) delete process.env.RS_OP_TIMEOUT_MS;
      else process.env.RS_OP_TIMEOUT_MS = saved;
    }
  });
});

test('같은 쓰기 다시 보내기: 답을 받기 전에 연결이 끊긴 요청도 다시 보내면 앞 결과를 한 번 받음(채팅이 두 번 가지 않게, R3C-5)', async () => {
  let n = 0;
  let started!: () => void;
  const running = new Promise<void>((r) => (started = r));
  let release!: () => void;
  const gate = new Promise<void>((r) => (release = r));
  await serve(
    {
      runOp: async (_r, _h, op) => {
        if (op === 'send-chat') {
          n++;
          const mine = n;
          started();
          // 첫 작업은 시험이 풀 때 끝남(40회차 R40C-1: 시간이 아니라 '서버가 끊김을 안 뒤'로 순서를 정함)
          if (mine === 1) await gate;
          return { n: mine };
        }
        return {};
      }
    },
    async (base, book, _st, srv) => {
      const { key } = await book.create({ role: 'teacher', email: 'me@x', name: '가상선생', refreshToken: 'rt' });
      const body = { to: ['a@x'], text: '안녕' };
      // 서버가 첫 요청의 연결이 끊긴 것을 알아챘을 때(서버 자신의 'close' 처리는 이 뒤에 같은 차례로 돎)
      let sawClose!: () => void;
      const serverClosed = new Promise<void>((r) => (sawClose = r));
      srv.once('request', (_req, res) => res.once('close', () => sawClose()));
      // 부르는 쪽(피클·Claude)의 시간 제한이 서버보다 짧아 먼저 끊음
      const ac = new AbortController();
      const first = fetch(`${base}/v1/ops/send-chat`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${key}` },
        body: JSON.stringify(body),
        signal: ac.signal
      }).catch(() => undefined);
      await running;
      ac.abort();
      await first;
      let cap: NodeJS.Timeout | undefined;
      await Promise.race([
        serverClosed,
        new Promise((_r, no) => (cap = setTimeout(() => no(new Error('서버가 끊긴 연결을 5초 안에 알아채지 못함')), 5000)))
      ]).finally(() => clearTimeout(cap));
      // 끊김 처리가 다 돈 뒤에 작업을 끝냄
      await new Promise((r) => setImmediate(r));
      release();
      await new Promise((r) => setTimeout(r, 0));
      assert.equal(n, 1);
      const again = await j(post(`${base}/v1/ops/send-chat`, body, key));
      assert.equal(again.status, 200);
      assert.deepEqual(again.body.result, { n: 1 }, '새로 보내지 않고 앞 결과');
      assert.equal(n, 1);
      // 앞 결과는 한 번만: 그 뒤 같은 값은 일부러 보낸 새 요청
      await j(post(`${base}/v1/ops/send-chat`, body, key));
      assert.equal(n, 2);
    }
  );
});

test('키 지우기 글: 이름표·만든 날이 없어도 자연스럽게(R3U-23)', () => {
  assert.equal(keyName(undefined, ''), '이름표 없는 키');
  assert.equal(keyName('', '2026-03-02'), '이름표 없는 키(만든 날 2026-03-02)');
  assert.equal(keyName('피클', '2026-03-02'), "'피클' 키(만든 날 2026-03-02)");
  assert.equal(keyName('피클', undefined), "'피클' 키");
  const done = setupDoneHtml(false, { manage: 'm1' });
  assert.doesNotMatch(done, /이름표 없는'/);
  assert.match(done, /function keyName/);
  assert.match(done, /메일 주소로 찾은 옛 키/);
  // 화면 스크립트의 keyName이 서버의 keyName과 같은 결과
  const js = /function keyName\(label,day\)\{[^\n]*?\}(?=\n)/.exec(done);
  assert.ok(js);
  const fn = new Function(`${js![0]}; return keyName;`)() as (l?: string, d?: string) => string;
  for (const [l, d] of [[undefined, ''], ['', '2026-03-02'], ['피클', '2026-03-02'], ['피클', undefined]] as [string | undefined, string | undefined][]) assert.equal(fn(l, d), keyName(l, d));
});

/** 웹 로그인 시험용 가짜 MSAL(로그인·동의 창을 흉내만 냄) */
function fakePca(o: { declineChannel?: string; channelConsented?: boolean }) {
  const calls: { kind: string; scopes: string[] }[] = [];
  const account = { username: 'me@x' };
  const has = (scopes: string[]): boolean => scopes.every((x) => BASE_GRAPH_SCOPES.indexOf(x) >= 0 || !!o.channelConsented);
  const pca = {
    getAccount: () => null,
    getActiveAccount: () => null,
    getAllAccounts: () => [],
    setActiveAccount: () => undefined,
    loginPopup: async (r: { scopes: string[] }) => {
      calls.push({ kind: 'login', scopes: r.scopes });
      // 관리자 동의가 없는 학교에서 채널 권한까지 청하면 선생님이 '거절'할 수 있음
      if (r.scopes.some((x) => CHANNEL_GRAPH_SCOPES.indexOf(x) >= 0) && o.declineChannel) throw Object.assign(new Error(o.declineChannel), { errorCode: o.declineChannel });
      return { accessToken: 'a', account };
    },
    acquireTokenPopup: async (r: { scopes: string[] }) => {
      calls.push({ kind: 'popup', scopes: r.scopes });
      if (r.scopes.some((x) => CHANNEL_GRAPH_SCOPES.indexOf(x) >= 0) && o.declineChannel) throw Object.assign(new Error(`${o.declineChannel}: declined`), { errorCode: o.declineChannel });
      return { accessToken: 'p', account };
    },
    acquireTokenSilent: async (r: { scopes: string[] }) => {
      calls.push({ kind: 'silent', scopes: r.scopes });
      if (!has(r.scopes)) throw Object.assign(new Error('consent_required'), { errorCode: 'consent_required' });
      return { accessToken: 's', account };
    },
    ssoSilent: async (r: { scopes: string[] }) => {
      calls.push({ kind: 'sso', scopes: r.scopes });
      return { accessToken: 'o', account };
    }
  };
  return { pca, calls };
}

test('웹 로그인: 채널 권한은 로그인 때 받지 않고, 채널을 쓸 때만 안내 뒤 받으며, 거절해도 로그인은 그대로(R3U-3·R3F-8)', async () => {
  assert.deepEqual(GRAPH_SCOPES, BASE_GRAPH_SCOPES);
  CHANNEL_GRAPH_SCOPES.forEach((x) => assert.equal(GRAPH_SCOPES.indexOf(x), -1));
  for (const code of ['AADSTS65004', 'access_denied', 'user_cancelled']) {
    const { pca, calls } = fakePca({ declineChannel: code });
    const p = new (MsalTokenProvider as unknown as new (pca: unknown, hint?: string, teams?: boolean) => MsalTokenProvider)(pca);
    const notes: (string | undefined)[] = [];
    p.onConsentNotice((t) => notes.push(t));
    // 로그인: 채널 권한을 청하지 않아 거절할 일이 없음
    await p.login();
    assert.ok(p.signedIn);
    assert.deepEqual(calls[0].scopes, BASE_GRAPH_SCOPES);
    // 보통 호출도 채널 권한 없이 조용히
    assert.equal(await p.getToken(), 's');
    assert.ok(calls.filter((c) => c.kind === 'silent').every((c) => c.scopes.every((x) => CHANNEL_GRAPH_SCOPES.indexOf(x) < 0)));
    // 채널에 올릴 때: 안내 막대 → 동의 창 → 거절이면 그 기능만 멈추고 알기 쉬운 글
    let err: (Error & { status?: number }) | undefined;
    try {
      await p.getTokenFor(CHANNEL_GRAPH_SCOPES);
    } catch (e) {
      err = e as Error & { status?: number };
    }
    assert.ok(err, code);
    assert.deepEqual(notes, [CHANNEL_CONSENT_NOTICE, undefined], '창 앞에 안내, 끝나면 닫음');
    assert.ok(p.signedIn, '거절해도 로그인은 그대로');
    assert.equal(await p.getToken(), 's', '거절 뒤에도 다른 기능은 그대로');
    assert.ok(isDeclined({ errorCode: code }));
    assert.equal(err!.message, CHANNEL_DECLINED_TEXT);
    assert.equal(err!.status, undefined, "403을 붙이지 않음(화면이 '팀 구성원 확인'으로 잘못 안내하지 않게)");
  }
  // 관리자가 미리 동의한 학교: 창·안내 없이 조용히
  const ok = fakePca({ channelConsented: true });
  const p2 = new (MsalTokenProvider as unknown as new (pca: unknown) => MsalTokenProvider)(ok.pca);
  const notes2: (string | undefined)[] = [];
  p2.onConsentNotice((t) => notes2.push(t));
  await p2.login();
  assert.equal(await p2.getTokenFor(CHANNEL_GRAPH_SCOPES), 's');
  assert.deepEqual(notes2, []);
  assert.equal(ok.calls.filter((c) => c.kind === 'popup').length, 0);
  assert.match(authErrorText({ errorCode: 'AADSTS65004' }), /'동의'를 누르지 않아/);
});

test('채널 권한: 관리자 승인이 필요한 학교는 한 번 알리고 창을 되풀이하지 않음, 팝업 차단 글은 있는 단추를 말함(R4F-8·R4U-2)', async () => {
  type P = new (pca: unknown, hint?: string, teams?: boolean) => MsalTokenProvider;
  const tryCh = async (p: MsalTokenProvider): Promise<string> => {
    try {
      await p.getTokenFor(CHANNEL_GRAPH_SCOPES);
      return 'ok';
    } catch (e) {
      return (e as Error).message;
    }
  };
  const popups = (calls: { kind: string }[]): number => calls.filter((c) => c.kind === 'popup').length;
  // 창을 두 번 닫거나 거절함(실수였을 수 있음): 처음엔 다시 해 볼 수 있게, 두 번째부터는 '관리자가 승인해야'라고 단정하지 않고
  // 앱을 다시 열기 전까지 멈춘다는 것과 다시 해 보는 방법을 알림(R5U-1)
  for (const code of ['user_cancelled', 'AADSTS65004']) {
    const { pca, calls } = fakePca({ declineChannel: code });
    const p = new (MsalTokenProvider as unknown as P)(pca);
    await p.login();
    assert.equal(await tryCh(p), CHANNEL_DECLINED_TEXT);
    assert.match(CHANNEL_DECLINED_TEXT, /관리자 승인 필요/);
    assert.equal(await tryCh(p), CHANNEL_STOPPED_TEXT, code);
    assert.doesNotMatch(CHANNEL_STOPPED_TEXT, /관리자가 승인해야 합니다/);
    assert.match(CHANNEL_STOPPED_TEXT, /앱을 닫았다 다시 열기 전까지는/);
    assert.match(CHANNEL_STOPPED_TEXT, /두 번 모두 '동의'를 누르지 않아/);
    assert.match(CHANNEL_STOPPED_TEXT, /실수로 닫았다면 앱을 닫았다 다시 연 뒤/);
    assert.match(CHANNEL_STOPPED_TEXT, /Need admin approval/);
    const n = popups(calls);
    assert.equal(await tryCh(p), CHANNEL_STOPPED_TEXT);
    assert.equal(popups(calls), n, '두 번 거절한 뒤에는 앱을 다시 열기 전까지 동의 창을 다시 띄우지 않음');
    assert.equal(await p.getToken(), 's', '다른 기능은 그대로');
  }
  // 관리자 쪽 위치는 클라이언트 ID로 찾게(Entra 앱 이름은 저장소에 정해져 있지 않아 단정하지 않음, R6U-5), '이 창에서는' 대신 '앱을 다시 열기 전까지는'(R5U-1)
  for (const t of [channelAdminText('00000000-0000-0000-0000-000000000001'), channelStoppedText('00000000-0000-0000-0000-000000000001')]) {
    // 'ID가 ○○인 앱'으로 써서 ID 끝 글자에 따른 조사 문제가 없게(R8U-6)
    assert.match(t, /앱 등록 › 모든 애플리케이션에서 클라이언트 ID가 00000000-0000-0000-0000-000000000001인 앱\(앱 이름은 학교마다 다릅니다\) › API 사용 권한/);
    assert.doesNotMatch(t, /학교가 등록할 때 정한 이름/);
    assert.doesNotMatch(t, /'대진고 편의 기능'/);
    assert.doesNotMatch(t, /이 앱 ›|이 창에서/);
  }
  assert.match(CHANNEL_ADMIN_TEXT, /앱을 닫았다 다시 열기 전까지는/);
  // 앱 설정의 클라이언트 ID가 있으면 안내 글에 그대로
  {
    const { pca } = fakePca({ declineChannel: 'AADSTS65001' });
    const p = new (MsalTokenProvider as unknown as new (pca: unknown, hint?: string, teams?: boolean, clientId?: string) => MsalTokenProvider)(pca, undefined, false, 'cid-1');
    await p.login();
    assert.equal(await tryCh(p), channelAdminText('cid-1'));
  }
  // 채널이 아닌 추가 권한(웹 버전 SharePoint 권한 등) 창을 닫음: 없는 [다시 로그인] 단추 대신 '같은 단추를 다시'(R5U-6)
  for (const code of ['user_cancelled', 'AADSTS65004', 'access_denied']) {
    const { pca } = fakePca({ declineChannel: code });
    const sp = ['https://contoso.sharepoint.com/AllSites.FullControl'];
    // 조용히는 안 됨(동의 없음, fakePca가 consent_required) → 동의 창에서 거절·닫기
    const pca2 = {
      ...pca,
      acquireTokenPopup: async () => {
        throw Object.assign(new Error(`${code}: declined`), { errorCode: code });
      }
    };
    const p = new (MsalTokenProvider as unknown as P)(pca2);
    await p.login();
    let m = '';
    try {
      await p.getTokenFor(sp);
    } catch (e) {
      m = (e as Error).message;
      assert.equal((e as { errorCode?: string }).errorCode, code, '오류 코드는 남김');
    }
    assert.equal(m, SCOPE_DECLINED_TEXT, code);
    assert.doesNotMatch(m, /다시 로그인/);
    assert.match(m, /같은 단추를 다시/);
  }
  // 승인 필요 오류(AADSTS90094): 바로 관리자 승인 안내(권한 이름 그대로), 그 뒤 창 없음
  {
    const { pca, calls } = fakePca({ declineChannel: 'AADSTS90094' });
    const p = new (MsalTokenProvider as unknown as P)(pca);
    await p.login();
    assert.equal(await tryCh(p), CHANNEL_ADMIN_TEXT);
    for (const name of ['ChannelMessage.Send', 'Team.ReadBasic.All', 'Channel.ReadBasic.All']) assert.ok(CHANNEL_ADMIN_TEXT.indexOf(name) >= 0, name);
    const n = popups(calls);
    await tryCh(p);
    assert.equal(popups(calls), n);
  }
  // 브라우저 팝업 차단: [다시 로그인](없는 단추) 대신 '같은 단추를 다시'
  {
    const { pca } = fakePca({ declineChannel: 'popup_window_error' });
    const p = new (MsalTokenProvider as unknown as P)(pca);
    await p.login();
    const m = await tryCh(p);
    assert.equal(m, scopePopupBlockedText(false));
    assert.doesNotMatch(m, /다시 로그인/);
    assert.match(m, /같은 단추를 다시/);
  }
  // Teams 안(NAA): 안내 막대·오류 글에 브라우저 팝업 이야기를 하지 않음
  {
    const { pca } = fakePca({ declineChannel: 'popup_window_error' });
    const p = new (MsalTokenProvider as unknown as P)(pca, undefined, true);
    const notes: (string | undefined)[] = [];
    p.onConsentNotice((t) => notes.push(t));
    await p.login();
    const m = await tryCh(p);
    assert.deepEqual(notes, [CHANNEL_CONSENT_NOTICE_TEAMS, undefined]);
    assert.doesNotMatch(CHANNEL_CONSENT_NOTICE_TEAMS, /브라우저|팝업/);
    assert.doesNotMatch(m, /브라우저|팝업|다시 로그인/);
  }
});

// ── main PR 97: 키 목록 화면(/keys) ──

test('키 목록 화면(/keys): 앱 관리자만, 볼 때·지울 때마다 관리자인지 다시 확인, 지운 키는 바로 못 씀', async () => {
  const st = store();
  const who = { admin: true, listed: true };
  let checks = 0;
  const srv = createServer({
    store: st,
    tokenKey: tk(),
    auth: { tenantId: 't', clientId: 'c' },
    hooks: {
      redeemCode: async () => ({ access_token: 'x.e30.y', refresh_token: 'rt', expires_in: 3600 }),
      checkCreator: async () => {
        checks++;
        if (!who.listed) throw Object.assign(new Error('앱 선생님 명단에 있는 계정만 키를 만들 수 있습니다.'), { status: 403 });
        return { email: 'Boss@x', name: '관리자', admin: who.admin };
      },
      runOp: async (rec, _h, op) => ({ role: rec.role, op })
    }
  });
  await new Promise<void>((r) => srv.listen(0, '127.0.0.1', r));
  const base = `http://127.0.0.1:${(srv.address() as AddressInfo).port}`;
  try {
    // 선생님 키 하나 만들어 둠(관리자가 선생님용으로)
    const s0 = await j(post(`${base}/setup/start`, { label: '피클' }));
    const made = await (await fetch(`${base}/setup/callback?code=CODE&state=${s0.body.flowId}`)).text();
    const cm = /C="([A-Za-z0-9_-]+)"/.exec(made);
    const tkey = String((await j(post(`${base}/setup/choose`, { pendingId: cm![1], kind: 'teacher' }))).body.key);
    assert.match(tkey, /^rst_/);
    // 한 번 써서 마지막 사용이 적히게(기다리지 않고 적으니 잠깐 둠)
    assert.equal((await j(fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${tkey}` } }))).status, 200);
    await new Promise((r2) => setTimeout(r2, 50));

    const page = await fetch(`${base}/keys`);
    assert.equal(page.status, 200);
    assert.match(page.headers.get('content-security-policy') || '', /frame-ancestors 'none'/);
    assert.doesNotMatch(await page.text(), /rs[at]_[A-Za-z0-9_-]{43}/);

    const login = async (): Promise<{ status: number; html: string; session?: string }> => {
      const s = await j(post(`${base}/keys/start`, {}));
      assert.equal(s.status, 200);
      const u = new URL(String(s.body.authorizeUrl));
      assert.match(String(u.searchParams.get('redirect_uri')), /\/setup\/callback$/);
      const r = await fetch(`${base}/setup/callback?code=CODE&state=${u.searchParams.get('state')}`);
      const html = await r.text();
      const m = /var S="([A-Za-z0-9_-]+)"/.exec(html);
      return { status: r.status, html, session: m ? m[1] : undefined };
    };

    const a = await login();
    assert.equal(a.status, 200);
    assert.ok(a.session, '관리자는 관리 표를 받음');
    assert.doesNotMatch(a.html, /rs[at]_[A-Za-z0-9_-]{43}/, '화면에 키 원문 없음');
    const list = await j(post(`${base}/keys/list`, { session: a.session }));
    assert.equal(list.status, 200);
    const rows = list.body.result as { id: string; role: string; name: string; lastUsedAt?: string; hash?: string; refresh?: string }[];
    assert.equal(rows.length, 1);
    assert.equal(rows[0].role, 'teacher');
    assert.ok(rows[0].lastUsedAt, '마지막 사용이 적힘(admin-keys와 같은 이름)');
    assert.equal(rows[0].hash, undefined);
    assert.equal(rows[0].refresh, undefined);

    // 잘못되거나 없는 로그인 표
    assert.equal((await j(post(`${base}/keys/list`, {}))).status, 401);
    assert.equal((await j(post(`${base}/keys/list`, { session: 'A'.repeat(24) }))).status, 401);
    assert.equal((await j(post(`${base}/keys/revoke`, { session: a.session, id: '../x' }))).status, 400);
    assert.equal((await j(post(`${base}/keys/revoke`, { session: a.session, id: '0123456789ab' }))).status, 404);

    // 관리자에서 빠지면 같은 로그인 표로도 못 봄
    who.admin = false;
    const n = checks;
    assert.equal((await j(post(`${base}/keys/list`, { session: a.session }))).status, 403);
    assert.equal((await j(post(`${base}/keys/revoke`, { session: a.session, id: rows[0].id }))).status, 403);
    assert.ok(checks >= n + 2, '부를 때마다 다시 확인');
    // 관리자 아닌 계정은 로그인해도 표를 못 받음
    const b = await login();
    assert.equal(b.status, 403);
    assert.equal(b.session, undefined);
    assert.match(b.html, /앱 관리자 계정만/);
    // 명단에도 없는 계정도 같은 안내
    who.listed = false;
    const c = await login();
    assert.equal(c.status, 403);
    assert.match(c.html, /앱 관리자 계정만/);

    // 다시 관리자: 지우기
    who.admin = true;
    who.listed = true;
    const del = await j(post(`${base}/keys/revoke`, { session: a.session, id: rows[0].id }));
    assert.equal(del.status, 200);
    assert.equal(((await j(post(`${base}/keys/list`, { session: a.session }))).body.result as unknown[]).length, 0);
    assert.equal((await j(fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${tkey}` } }))).status, 401, '지운 키는 바로 못 씀');

    // 두 번 지우기는 되돌려 주기(X-RS-Replayed) 없이 404(이미 지움)
    const again = await j(post(`${base}/keys/revoke`, { session: a.session, id: rows[0].id }));
    assert.equal(again.status, 404);
    assert.equal(again.headers.get('x-rs-replayed'), null);

    // 로그아웃하면 표가 사라짐
    assert.equal((await j(post(`${base}/keys/logout`, { session: a.session }))).status, 200);
    assert.equal((await j(post(`${base}/keys/list`, { session: a.session }))).status, 401);
    assert.equal(await st.get(`manage/${a.session}.json`), undefined);

    // 키 목록 로그인 흐름 기록이 없어도(새로 고침·뒤로) 키 만들기 화면이 아니라 키 목록 화면으로 안내
    const lost = await fetch(`${base}/setup/callback?code=CODE&state=keys_${'A'.repeat(22)}`);
    assert.equal(lost.status, 404);
    const lostHtml = await lost.text();
    assert.match(lostHtml, /키 목록/);
    assert.match(lostHtml, /href="\/keys"/);
    // '내 키 보기·지우기'(본인 키)는 그대로 키 만들기 화면 쪽 흐름: 키 목록 관리 표를 주지 않음
    const mine = await j(post(`${base}/setup/start`, { purpose: 'manage' }));
    const mineHtml = await (await fetch(`${base}/setup/callback?code=CODE&state=${mine.body.flowId}`)).text();
    assert.doesNotMatch(mineHtml, /var S="/);
    assert.doesNotMatch(mineHtml, /\/keys\/list/);
  } finally {
    srv.close();
  }
});

test('키 장부: 마지막 사용은 키 기록에 하루에 한 번, 예전 keys-used/ 기록도 읽고, 지우면 함께 사라짐', async () => {
  const st = store();
  const book = new KeyBook(st, tk());
  const made = await book.create({ role: 'teacher', email: 'a@x', name: '가', refreshToken: 'rt' });
  const hash = hashKey(made.key);
  assert.equal(TOUCH_EVERY_MS, 24 * 60 * 60 * 1000);
  assert.equal((await book.listWithUse())[0].lastUsedAt, undefined);
  const t0 = Date.parse('2026-12-15T01:00:00Z');
  await book.touch(hash, t0);
  assert.equal((await book.listWithUse())[0].lastUsedAt, new Date(t0).toISOString());
  // 하루 안에는 다시 적지 않고, 넘으면 적음
  await book.touch(hash, t0 + 23 * 60 * 60 * 1000);
  assert.equal((await book.listWithUse())[0].lastUsedAt, new Date(t0).toISOString());
  await book.touch(hash, t0 + 25 * 60 * 60 * 1000);
  assert.equal((await book.listWithUse())[0].lastUsedAt, new Date(t0 + 25 * 60 * 60 * 1000).toISOString());
  // 예전 서버가 keys-used/에 적은 값이 더 늦으면 그 값, 더 이르면 키 기록 값
  await st.put(`keys-used/${hash}.json`, JSON.stringify({ at: '2026-12-16T05:00:00.000Z' }));
  assert.equal((await book.listWithUse())[0].lastUsedAt, '2026-12-16T05:00:00.000Z');
  await st.put(`keys-used/${hash}.json`, JSON.stringify({ at: '2026-12-14T05:00:00.000Z' }));
  assert.equal((await book.listWithUse())[0].lastUsedAt, new Date(t0 + 25 * 60 * 60 * 1000).toISOString());
  // 지운 키는 마지막 사용 기록으로 되살아나지 않고, 예전 기록도 함께 지움
  await book.revoke(made.info.id);
  assert.equal(await st.get(`keys-used/${hash}.json`), undefined);
  assert.equal(await book.touch(hash, t0 + 3 * 24 * 60 * 60 * 1000), false);
  assert.equal(await st.get(`keys/${hash}.json`), undefined);
});

// ── 8회차(R8F-4): 2.3.6이 만든 예전 커넥터 키 ──

/** 2.3.6처럼 via·clientId 없이 이름표만 '… 커넥터'인 키를 만들고 만든 때를 앞으로 돌림(시험 날짜와 관계없게) */
async function oldStyleKey(st: IStore, book: KeyBook, o: { email: string; oid?: string; label: string; at?: string }): Promise<{ key: string; id: string }> {
  const made = await book.create({ role: 'teacher', email: o.email, name: '가상선생', oid: o.oid, label: o.label, refreshToken: 'rt' });
  const hash = hashKey(made.key);
  const at = o.at || '2026-12-10T01:00:00.000Z';
  const rec = JSON.parse(String(await st.get(`keys/${hash}.json`)));
  await st.put(`keys/${hash}.json`, JSON.stringify({ ...rec, createdAt: at }));
  const idx = JSON.parse(String(await st.get('keys/index.json'))) as { hash: string; createdAt: string; oid?: string }[];
  // 2.3.6 목록 줄에는 oid가 없었음(기록에만)
  await st.put('keys/index.json', JSON.stringify(idx.map((r) => (r.hash === hash ? (({ oid: _o, ...x }) => ({ ...x, createdAt: at }))(r) : r))));
  return { key: made.key, id: made.info.id };
}

test('예전 커넥터 키 알아보기: via 없음 + 이름표 끝 커넥터 + 2.4.0 전에 만든 키만(R8F-4)', () => {
  assert.equal(isOldConnectorKey({ label: 'Claude 커넥터', createdAt: '2026-12-10T01:00:00Z' }), true);
  assert.equal(isOldConnectorKey({ label: 'Claude 커넥터', createdAt: '2026-12-10T01:00:00Z', via: 'connector' }), false, '새 커넥터 키는 따로 표시');
  assert.equal(isOldConnectorKey({ label: '피클', createdAt: '2026-12-10T01:00:00Z' }), false);
  assert.equal(isOldConnectorKey({ label: '내 커넥터', createdAt: '2026-12-20T01:00:00Z' }), false, '그 뒤에 만든 보통 키는 이름표가 같아도 아님');
  assert.equal(isOldConnectorKey({ label: 'Claude 커넥터' }), false, '만든 때 모름');
  assert.ok(Date.parse(OLD_CONNECTOR_BEFORE) > Date.parse('2026-12-15T23:00:00+09:00'));
});

test('예전 커넥터 키: 내 키·/keys 목록에 표시만, 같은 분이 다시 연결해도 지우지 않음(R8F-4, 10회차 R10C-3)', async () => {
  const hooks = {
    ...realPathHooks({ admin: true, roster: true }),
    checkCreator: async () => ({ email: 'me@x', name: '가상선생', oid: 'oid-1', admin: true }),
    identify: async () => ({ email: 'me@x', oid: 'oid-1' })
  };
  await serve(hooks, async (base, book, st) => {
    const mineOld = await oldStyleKey(st, book, { email: 'me@x', oid: 'oid-1', label: 'Claude 커넥터' });
    const otherName = await oldStyleKey(st, book, { email: 'me@x', oid: 'oid-1', label: '다른앱 커넥터' });
    const otherPerson = await oldStyleKey(st, book, { email: 'other@x', oid: 'oid-2', label: 'Claude 커넥터' });
    const noOid = await oldStyleKey(st, book, { email: 'me@x', label: 'Claude 커넥터' });
    // 2.4.0 뒤에 선생님이 이름표를 'Claude 커넥터'로 적어 만든 보통 키
    const plain = await oldStyleKey(st, book, { email: 'me@x', oid: 'oid-1', label: 'Claude 커넥터', at: '2026-12-20T01:00:00.000Z' });

    // 내 키 목록: 예전 커넥터 키 표시
    const s = await j(post(`${base}/setup/start`, { purpose: 'manage' }));
    const html = await (await fetch(`${base}/setup/callback?code=CODE&state=${s.body.flowId}`)).text();
    const sid = /M="([A-Za-z0-9_-]+)"/.exec(html)![1];
    const l = await j(post(`${base}/setup/mykeys`, { session: sid }));
    const keys = l.body.keys as { id: string; oldConnector?: boolean; connector?: boolean }[];
    const flag = (id: string): boolean => !!(keys.find((k) => k.id === id) || {}).oldConnector;
    assert.equal(flag(mineOld.id), true);
    assert.equal(flag(otherName.id), true);
    assert.equal(flag(noOid.id), true);
    assert.equal(flag(plain.id), false, '2.4.0 뒤에 만든 보통 키는 이름표가 같아도 표시하지 않음');

    // /keys 목록에도 표시
    const ks = await j(post(`${base}/keys/start`, {}));
    const kh = await (await fetch(`${base}/setup/callback?code=CODE&state=${new URL(String(ks.body.authorizeUrl)).searchParams.get('state')}`)).text();
    const ksid = /var S="([A-Za-z0-9_-]+)"/.exec(kh)![1];
    const kl = (await j(post(`${base}/keys/list`, { session: ksid }))).body.result as { id: string; oldConnector?: boolean }[];
    assert.equal(!!kl.find((k) => k.id === otherPerson.id)!.oldConnector, true);
    assert.equal('hash' in kl.find((k) => k.id === otherPerson.id)!, false);

    // 같은 분이 Claude 커넥터를 다시 연결
    const c = await connectFlow(base, 'admin');
    assert.ok(c.token);
    const alive = async (k: string): Promise<number> => (await fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${k}` } })).status;
    assert.equal(await alive(mineOld.key), 200, '같은 분·같은 이름표라도 2.3.6 키는 어느 Claude 연결 것인지 몰라 지우지 않음(표시만, R10C-3)');
    assert.equal(await alive(otherName.key), 200, '이름표가 다르면 둠(표시만)');
    assert.equal(await alive(otherPerson.key), 200, '다른 분 키는 둠');
    assert.equal(await alive(noOid.key), 200, '메일로만 찾은 옛 키는 둠');
    assert.equal(await alive(plain.key), 200, '2.4.0 뒤에 만든 보통 키는 둠');
    assert.equal(await alive(c.token!), 200);
  });
});

// ── 9회차(R9C-6): 다시 연결할 때 지우는 키는 새 키보다 먼저 만든 키만, 기록에 clientId가 있으면 같은 clientId만 ──
test('다시 연결: 먼저 만든 같은 클라이언트 키만 지우고, 새 키보다 나중에 만든 키·다른 클라이언트 키·2.3.6 키는 둠(R9C-6, R10C-3)', async () => {
  const hooks = {
    ...realPathHooks({ admin: true, roster: true }),
    checkCreator: async () => ({ email: 'me@x', name: '가상선생', oid: 'oid-1', admin: true }),
    identify: async () => ({ email: 'me@x', oid: 'oid-1' })
  };
  await serve(hooks, async (base, book, st) => {
    const reg = await j(post(`${base}/oauth/register`, { client_name: 'Claude', redirect_uris: ['https://claude.ai/api/mcp/auth_callback'] }));
    const clientId = String(reg.body.client_id);
    /** 키 기록과 목록 줄을 함께 고침(만든 때·clientId) */
    const patch = async (key: string, p: Record<string, unknown>): Promise<void> => {
      const hash = hashKey(key);
      const rec = JSON.parse(String(await st.get(`keys/${hash}.json`)));
      await st.put(`keys/${hash}.json`, JSON.stringify({ ...rec, ...p }));
      const idx = JSON.parse(String(await st.get('keys/index.json'))) as { hash: string }[];
      await st.put('keys/index.json', JSON.stringify(idx.map((r) => (r.hash === hash ? { ...r, ...p } : r))));
    };
    const mk = (o: Record<string, unknown>) =>
      book.create({ role: 'teacher', email: 'me@x', name: '가상선생', oid: 'oid-1', label: 'Claude 커넥터', refreshToken: 'rt', ...o });
    // 같은 클라이언트로 먼저 만든 커넥터 키: 지움
    const earlier = await mk({ via: 'connector', clientId });
    await patch(earlier.key, { createdAt: '2026-03-02T01:00:00.000Z' });
    // 같은 클라이언트지만 이번 키보다 나중에 만든 키(거의 동시에 한 다른 연결): 둠
    const later = await mk({ via: 'connector', clientId });
    await patch(later.key, { createdAt: '2099-01-01T00:00:00.000Z' });
    // 다른 Claude 연결(다른 클라이언트)이 먼저 만든 커넥터 키: 둠
    const otherClient = await mk({ via: 'connector', clientId: 'other-client' });
    await patch(otherClient.key, { createdAt: '2026-03-02T01:00:00.000Z' });
    // 2.3.6 키(via·clientId 없음, 같은 분·같은 이름표): 어느 연결 것인지 몰라 둠(R10C-3)
    const oldMine = await oldStyleKey(st, book, { email: 'me@x', oid: 'oid-1', label: 'Claude 커넥터' });

    const verifier = 'v'.repeat(50);
    const challenge = createHash('sha256').update(verifier).digest('base64url');
    const q = new URLSearchParams({ response_type: 'code', client_id: clientId, redirect_uri: 'https://claude.ai/api/mcp/auth_callback', state: 'S1', code_challenge: challenge, code_challenge_method: 'S256' });
    const a = await fetch(`${base}/oauth/authorize?${q}`, { redirect: 'manual' });
    const ms = new URL(a.headers.get('location') || '');
    const html = await (await fetch(`${base}/setup/callback?code=CODE&state=${ms.searchParams.get('state')}`)).text();
    const pid = /P="([A-Za-z0-9_-]+)"/.exec(html)![1];
    const c = await approve(base, pid, 'admin', clientId, verifier);
    assert.ok(c.token);
    const alive = async (k: string): Promise<number> => (await fetch(`${base}/v1/key`, { headers: { Authorization: `Bearer ${k}` } })).status;
    assert.equal(await alive(earlier.key), 401, '먼저 만든 같은 클라이언트 키는 지움');
    assert.equal(await alive(later.key), 200, '이번 키보다 나중에 만든 키는 둠(동시에 두 번 연결해도 둘 다 끊기지 않게)');
    assert.equal(await alive(otherClient.key), 200, '다른 클라이언트의 커넥터 키는 둠');
    assert.equal(await alive(oldMine.key), 200, '2.3.6 키는 지우지 않음(표시만)');
    assert.equal(await alive(c.token!), 200);
  });
});

test('내 키·/keys 글: 2.3.6 커넥터 키는 한 이름으로, 저절로 지워지지 않음과 지금 쓰고 있을 수 있다는 경고를 둘 다에, 메일로 찾은 옛 키는 다른 말(R9U-8, R10U-8)', () => {
  const page = keysHtml(false, { session: 's'.repeat(24), name: '김○○', email: 't000@example.com' });
  assert.doesNotMatch(page, /다시 연결했으면 지워도 됨|저절로 지워짐\)/);
  assert.ok(page.indexOf(OLD_CONNECTOR_KEYS) >= 0);
  assert.match(OLD_CONNECTOR_KEYS, /^앱 2\.3\.6 때 만든 Claude 커넥터 키로 보임\(다시 연결해도 저절로 지워지지 않음\. 그 선생님이 지금 이 키로 Claude를 쓰고 있을 수 있으니, 쓰지 않는 것이 확실할 때만 지우기\)$/);
  // 커넥터 키를 지울 때는 '키를 새로 만들기'가 아니라 커넥터 다시 연결
  assert.match(page, /Claude에서 커넥터를 다시 연결해야 합니다/);
  const done = setupDoneHtml(false, { manage: 'm1' });
  assert.match(done, /메일 주소로 찾은 옛 키/);
  assert.ok(done.indexOf(OLD_CONNECTOR_MINE) >= 0);
  assert.match(OLD_CONNECTOR_MINE, /지금 이 키로 Claude를 쓰고 있을 수 있으니, 쓰지 않는 것이 확실할 때만 지우세요/);
  // 부르는 이름은 하나
  for (const t of [OLD_CONNECTOR_KEYS, OLD_CONNECTOR_MINE]) assert.ok(t.startsWith(OLD_CONNECTOR_NAME));
  assert.doesNotMatch(page + done, /앱 2\.3\.6 때 만든 커넥터 키|저절로 지워집니다\. 지금/);
  assert.doesNotMatch(done, /예전 키\(메일 주소로 찾음\)|다시 연결했으면 지워도 됨/);
});

test('키 목록·내 키 화면 글: 마지막 사용 설명, 로그인 끝나면 다시 로그인 링크, 읽기 프로그램용 이름(R8U-8)', () => {
  const page = keysHtml(false, { session: 's'.repeat(24), name: '김○○', email: 't000@example.com' });
  // 키 자체가 안 보인다는 뜻으로 읽히지 않게
  assert.doesNotMatch(page, /써야 나옵니다/);
  assert.match(page, /키는 모두 목록에 나옵니다/);
  assert.match(page, /'마지막 사용'이 채워집니다\(그전에는 '기록 없음'\)/);
  // 401이면 오류 글 뒤에 다시 로그인 링크
  assert.match(page, /r\.status===401/);
  assert.match(page, /a\.href='\/keys'/);
  assert.match(page, /'다시 로그인'/);
  // 찾기 칸·지우기 단추 라벨
  assert.match(page, /aria-label="키 찾기"/);
  assert.match(page, /setAttribute\('aria-label',k\.name\+' 선생님의 '\+keyName\(/);
  const mine = setupDoneHtml(false, { manage: 'm1' });
  assert.match(mine, /마지막 사용은 하루에 한 번만 적어, 오늘 쓴 키도 어제 날짜로 보일 수 있습니다/);
  assert.match(mine, /setAttribute\('aria-label',name\+' 지우기'\)/);
});

test('학생 고르기(pickStudents): 비고의 정식 이름·영문 대소문자로도 찾고, 겹치면 409로 묻는다(9회차 R9F-4, 가짜 이름)', () => {
  const roster = [
    { grade: 2, cls: 1, num: 1, name: '가상학생', formalName: 'MAPLE TESTNAME' },
    { grade: 2, cls: 1, num: 2, name: '나가상' },
    { grade: 2, cls: 1, num: 3, name: '라가', formalName: '나가상' }
  ];
  assert.equal(pickStudents(roster, ['MAPLE TESTNAME'])[0].num, 1);
  assert.equal(pickStudents(roster, ['maple testname'])[0].num, 1);
  assert.equal(pickStudents(roster, ['가상학생'])[0].num, 1);
  // 이름 일부(정식 이름은 낱말 앞부분부터)
  assert.equal(pickStudents(roster, ['testname'])[0].num, 1);
  // 한 학생의 이름이면서 다른 학생의 정식 이름: 고르지 않고 409
  assert.throws(() => pickStudents(roster, ['나가상']), (e: { status?: number }) => e.status === 409);
  assert.throws(() => pickStudents(roster, ['OTHER NAME']), (e: { status?: number }) => e.status === 400);
});

test('학생 찾기: 정식 이름은 전체·낱말 앞부분 3글자 이상만, 비밀번호 바꾸기는 일부 일치면 409로 한 번 묻는다(10회차 R10C-4, 가짜 이름)', () => {
  const roster = [
    { grade: 2, cls: 1, num: 1, name: '가상학생', formalName: 'MAPLE TESTNAME' },
    { grade: 2, cls: 1, num: 2, name: '나가상', formalName: 'NGUYENVAN TESTA' },
    { grade: 2, cls: 1, num: 3, name: '다가상' }
  ];
  assert.equal(formalNameHas('MAPLE TESTNAME', 'maple testname'), true);
  assert.equal(formalNameHas('MAPLE TESTNAME', 'Mapl'), true);
  assert.equal(formalNameHas('MAPLE TESTNAME', 'test'), true);
  // 낱말 속 조각·두 글자는 맞지 않음
  assert.equal(formalNameHas('MAPLE TESTNAME', 'ple'), false);
  assert.equal(formalNameHas('MAPLE TESTNAME', 'ma'), false);
  assert.equal(formalNameHas('NGUYENVAN TESTA', 'van'), false);
  // 예전에는 'an'이 정식 이름 낱말 속에 든 한 학생으로 정해졌음 → 이제 찾지 못함(400)
  assert.throws(() => pickStudents(roster, ['an']), (e: { status?: number }) => e.status === 400);
  assert.throws(() => pickStudents(roster, ['ma']), (e: { status?: number }) => e.status === 400);
  // 읽기(학생 찾기)는 일부 일치로 고름
  assert.equal(pickStudents(roster, ['maple'])[0].num, 1);
  assert.equal(pickStudents(roster, ['가상학'])[0].num, 1);
  // 비밀번호 바꾸기(exact): 일부만 맞으면 번호를 다시 묻고, 똑같은 이름·번호는 그대로
  assert.throws(() => pickStudents(roster, ['maple'], true), (e: { status?: number; message?: string }) => e.status === 409 && /maple\(1번\)/.test(String(e.message)) && !/MAPLE|가상학생/.test(String(e.message)));
  assert.throws(() => pickStudents(roster, ['가상학'], true), (e: { status?: number }) => e.status === 409);
  assert.equal(pickStudents(roster, ['maple testname'], true)[0].num, 1);
  assert.equal(pickStudents(roster, ['1'], true)[0].num, 1);
  assert.equal(pickStudents(roster, ['다가상'], true)[0].num, 3);
});

// ── 38회차 R38C-2: 담임 반 학생이 통째로 나가는 세 작업을 가짜 자료로 실제로 불러 답에 이름·계정·파일 이름이 없는지 본다 ──
// 이름·계정·파일 이름은 모두 지어낸 것. Graph는 부르지 않는다(가짜 graph: 참여기록 엑셀만 돌려주고 나머지는 없음)

const R38_NAMES = /가상학생|나가상|다가상|MAPLE|TESTNAME|26_1010|senx0|가상학생 보고서|example\.invalid/;

async function r38ClassCtx(): Promise<{ ctx: ICtx; data: Record<string, unknown> }> {
  const s1 = { id: '10101', grade: 1, cls: 1, num: 1, name: '가상학생', formalName: 'MAPLE TESTNAME', email: '26_10101@x.kr', senAccount: 'senx01', courses: [] as unknown[] };
  const s2 = { id: '10102', grade: 1, cls: 1, num: 2, name: '나가상', email: '26_10102@x.kr', courses: [] as unknown[] };
  // 계정이 없는 학생: 학교 계정 찾기(가짜)가 계정을 붙여도 답에 나가면 안 됨
  const s3 = { id: '10103', grade: 1, cls: 1, num: 3, name: '다가상', courses: [] as unknown[] };
  const course = { key: 'k', grade: 1, block: 'A', section: 1, subject: '물리학', short: '물리', teacher: '가상담임', room: '101', course: '', remark: '', students: [s1, s2] };
  s1.courses.push(course);
  s2.courses.push(course);
  const { createLogWorkbook } = await import('../../src/webparts/reportSorter/services/excelSplit');
  // 참여기록: 1번은 보고서 냄(파일 이름에 학생 이름, 링크), 2번은 미제출 표시
  const log = await createLogWorkbook('1-1 참여기록', [
    ['10101', '가상학생', '탐구 보고서', '2026-12-01 09:00', '가상담임', '10101 가상학생 보고서.hwp', 'https://files.example.invalid/10101', '', '', '', ''],
    ['10102', '나가상', '탐구 보고서', '2026-12-01 09:00', '가상담임', '', '', '', '', '', '미제출']
  ]);
  const data: Record<string, unknown> = {
    settings: {},
    me: { id: 'me', displayName: '가상담임', userPrincipalName: 't@x.kr' },
    students: [s1, s2, s3],
    homerooms: [{ grade: 1, cls: 1, teacherName: '가상담임' }],
    settingsLoc: {},
    driveId: 'd',
    timetable: { courses: [course], students: [s1, s2, s3], byId: { '10101': s1, '10102': s2, '10103': s3 }, unmatchedRows: 0, emptyRows: 0, warnings: [] }
  };
  const graph = {
    findStudentAccount: async (id: string) => (id === '10103' ? '26_10103@x.kr' : undefined),
    getItemByPath: async (_d: string, path: string) => (/참여기록\.xlsx$/.test(path) ? { id: 'log', name: '참여기록.xlsx' } : undefined),
    downloadItem: async () => log,
    listChildren: async () => [],
    call: async () => ({ value: [] })
  };
  const ctx = {
    keyRole: 'teacher',
    access: { admin: false, myClasses: ['1-1'], myHomerooms: [{ grade: 1, cls: 1, teacherName: '가상담임' }] },
    cfg: { rootFolder: 'R' },
    graph,
    data
  } as unknown as ICtx;
  return { ctx, data };
}

function r38NoStudentInfo(label: string, out: unknown, data: Record<string, unknown>): void {
  const text = JSON.stringify(out);
  assert.doesNotMatch(text, R38_NAMES, `${label}: 학생 이름·계정·파일 이름·링크가 답에 있음`);
  assert.doesNotMatch(text, /"(name|email|formalName|senAccount|acctFound|url|fileName)":"[^"]*(가상학생|나가상|다가상|@)/, label);
  const g = privacyGuard(out, peopleOf(data as never));
  assert.equal(g.removedFields + g.trimmedStudents + g.maskedText, 0, `${label}: 마지막 검사에서 고칠 것이 있음(지침에 어긋난 칸·글)`);
}

test('my-class 답은 학년·반·번호만: 실제로 불러 이름·계정·정식 이름이 없음(2026-12-17, 38회차 R38C-2)', async () => {
  const { ctx, data } = await r38ClassCtx();
  assert.equal(findOp('students'), undefined);
  assert.doesNotMatch(findOp('my-class')!.summary, /formalName|email=/);
  const out = await findOp('my-class')!.run(ctx, {});
  const list = (Array.isArray(out) ? out : (out as { students: unknown[] }).students) as Record<string, unknown>[];
  assert.deepEqual(list, [
    { grade: 1, cls: 1, num: 1 },
    { grade: 1, cls: 1, num: 2 },
    { grade: 1, cls: 1, num: 3 }
  ]);
  r38NoStudentInfo('my-class', out, data);
});

test('class-reports 답은 활동마다 번호·파일 수만: 실제로 불러 학생 이름·파일 이름·링크가 없음(38회차 R38C-2)', async () => {
  const { ctx, data } = await r38ClassCtx();
  const out = (await findOp('class-reports')!.run(ctx, {})) as { class: string; students: number; activities: Record<string, unknown>[] };
  assert.equal(out.class, '1-1');
  assert.equal(out.activities.length, 1);
  const a = out.activities[0];
  assert.deepEqual([a.name, a.submitted, a.notSubmitted, a.noRecord, a.fileCount], ['탐구 보고서', [1], [2], [3], 1]);
  assert.deepEqual(Object.keys(a).sort(), ['done', 'fileCount', 'name', 'noRecord', 'notSubmitted', 'submitted', 'teacher']);
  r38NoStudentInfo('class-reports', out, data);
  // apiActivity만 따로: 앱 표 모양(이름·파일 이름·링크 있음)을 번호·수로 줄임
  const m = reportMatrix(data.students as never, [
    { studentId: '10101', name: '가상학생', activity: '탐구', when: '', teacher: '', fileName: '10101 가상학생.hwp', url: 'https://files.example.invalid/1', description: '', areas: '', remark: '', status: '' }
  ]);
  assert.match(JSON.stringify(m.activities[0]), /가상학생/, '앱 표에는 이름이 있음(시험이 헛돌지 않게)');
  r38NoStudentInfo('apiActivity', apiActivity(m.activities[0]), data);
});

test('class-teachers 답은 번호·학번만: 실제로 불러 선생님별·학생별 답에 학생 이름이 없고, 이름으로는 찾지 않음(38회차 R38C-2)', async () => {
  const { ctx, data } = await r38ClassCtx();
  const out = (await findOp('class-teachers')!.run(ctx, {})) as { teachers: { name: string; duties: { students: unknown }[] }[] };
  const t = out.teachers.find((x) => x.name === '가상담임');
  assert.ok(t, JSON.stringify(out));
  assert.deepEqual(t!.duties[0].students, ['1번', '2번']);
  r38NoStudentInfo('class-teachers', out, data);
  const one = (await findOp('class-teachers')!.run(ctx, { student: '10101' })) as { student: unknown; courses: unknown[] };
  assert.deepEqual(one.student, { num: 1, id: '10101' });
  assert.equal(one.courses.length, 1);
  r38NoStudentInfo('class-teachers student', one, data);
  for (const who of ['가상학생', 'maple testname', '1번 가상학생']) {
    await assert.rejects(() => findOp('class-teachers')!.run(ctx, { student: who }), (e: { status?: number; message?: string }) => e.status === 400 && !R38_NAMES.test(String(e.message)), who);
  }
  // 겹치거나 없는 번호의 오류 글에도 이름이 없음
  await assert.rejects(() => findOp('class-teachers')!.run(ctx, { student: '9' }), (e: { status?: number; message?: string }) => e.status === 400 && !R38_NAMES.test(String(e.message)));
  const twin = [
    { grade: 1, cls: 1, num: 1, name: '가상학생' },
    { grade: 1, cls: 1, num: 1, name: '나가상' }
  ];
  assert.throws(() => pickStudents(twin, ['1']), (e: { status?: number; message?: string }) => e.status === 409 && /1번/.test(String(e.message)) && !R38_NAMES.test(String(e.message)));
});

test('수업 조회 범위: 같은 이름 선생님 수업(교사 칸에 괄호 없는 같은 이름)은 내 수업으로 보지 않음(38회차 R38F-6·R38C-3)', async () => {
  // 지어낸 이름: 나 = 가나다(국어), 같은 이름 선생님 가나다(수학)
  const st = (id: string, cls: number) => ({ id, grade: 1, cls, num: 1, name: `학생${id}`, courses: [] as unknown[] });
  const s1 = st('10101', 1);
  const s2 = st('10201', 2);
  const s3 = st('10301', 3);
  const mk = (key: string, section: number, teacher: string, students: ReturnType<typeof st>[]) => {
    const c = { key, grade: 1, block: 'A', section, subject: '국어', short: '국어', teacher, room: '', course: '', remark: '', students };
    students.forEach((s) => s.courses.push(c));
    return c;
  };
  const a = mk('a', 1, '가나다(국어)', [s1]);
  const b = mk('b', 2, '가나다', [s2]);
  const c = mk('c', 3, '가나다(수학)', [s3]);
  const data = {
    settings: {},
    me: { id: 'me', displayName: '가나다(국어)', userPrincipalName: 'k@x.kr' },
    students: [s1, s2, s3],
    homerooms: [],
    timetable: { courses: [a, b, c], students: [s1, s2, s3], byId: { '10101': s1, '10201': s2, '10301': s3 }, unmatchedRows: 0, emptyRows: 0, warnings: [] }
  };
  const ctx = { keyRole: 'teacher', access: { admin: false, myClasses: [], myHomerooms: [] }, data } as unknown as ICtx;
  // 시험이 헛돌지 않게: B 칸은 보기용 판정으로 'shared'(같은 이름 묶음, 누구 것인지 모름)
  const { mineOf, myTeacherName } = await import('../../src/webparts/reportSorter/services/names');
  assert.equal(mineOf('가나다', myTeacherName(data as never)), 'shared');
  const scope = courseScope(ctx);
  assert.deepEqual([scope.course(a as never), scope.course(b as never), scope.course(c as never)], [true, false, false]);
  const out = (await findOp('courses')!.run(ctx, { grade: 1, withStudents: true })) as { courses: { teacher: string; roster?: string[] }[]; note?: string };
  assert.deepEqual(out.courses.map((x) => x.roster || null), [['10101'], null, null]);
  assert.match(String(out.note), /같은 이름만 있어/);
  const mine = (await findOp('courses')!.run(ctx, { mine: true, withStudents: true })) as { courses: { roster?: string[] }[] };
  assert.deepEqual(mine.courses.map((x) => x.roster || null), [['10101'], null], '내 수업 목록에는 같은 이름 수업도 보이되 학생은 없음');
  // 39회차 R39U-1: 같은 이름 수업 학생은 막되 까닭·푸는 방법을 알림(학번·이름은 글에 넣지 않음). 다른 선생님 수업 학생은 예전 글 그대로
  await assert.rejects(
    () => findOp('courses')!.run(ctx, { q: '10201' }),
    (e: { status?: number; message?: string }) =>
      e.status === 403 && e.message === COURSE_SHARED_MSG && /같은 이름/.test(e.message) && /이름\(과목\)/.test(e.message) && /적고, 그 이름이 내 계정에 연결돼 있으면/.test(e.message) && /계정 연결만으로는 보이지 않습니다/.test(e.message) && !/연결하면 보입니다/.test(e.message) && !/10201|학생10201/.test(e.message)
  );
  await assert.rejects(
    () => findOp('courses')!.run(ctx, { q: '10301' }),
    (e: { status?: number; message?: string }) => e.status === 403 && /내 담임 반 학생이나 내가 가르치는 수업 학생만/.test(String(e.message)) && !/같은 이름/.test(String(e.message))
  );
  assert.match(String(out.note), /이름\(과목\)/);
  assert.doesNotMatch(String(out.note), /연결하면 보입니다/);
  assert.equal(((await findOp('courses')!.run(ctx, { q: '10101' })) as { found: number }).found, 1);
  // 40회차 R40U-1·R40F-1: 글이 약속하는 대로인지. 계정 연결만으로는 괄호 없는 칸(B)이 풀리지 않고(같은 403·같은 글),
  // 괄호 칸(A)은 표시 이름에 괄호가 없는 나(누구인지 모름)도 연결하면 보임
  const linked = (displayName: string, link: boolean): ICtx =>
    ({
      ...ctx,
      data: {
        ...data,
        me: { ...data.me, displayName },
        settings: link ? { homonyms: [{ name: '가나다(국어)', email: 'k@x.kr' }] } : {}
      }
    }) as unknown as ICtx;
  await assert.rejects(
    () => findOp('courses')!.run(linked('가나다(국어)', true), { q: '10201' }),
    (e: { status?: number; message?: string }) => e.status === 403 && e.message === COURSE_SHARED_MSG
  );
  await assert.rejects(
    () => findOp('courses')!.run(linked('가나다', true), { q: '10201' }),
    (e: { status?: number; message?: string }) => e.status === 403 && e.message === COURSE_SHARED_MSG
  );
  await assert.rejects(() => findOp('courses')!.run(linked('가나다', false), { q: '10101' }), (e: { status?: number }) => e.status === 403);
  assert.equal(((await findOp('courses')!.run(linked('가나다', true), { q: '10101' })) as { found: number }).found, 1);
  // 관리자용 키 + 앱 관리자는 그대로 전체
  const admin = { ...ctx, keyRole: 'admin', access: { ...ctx.access, admin: true } } as unknown as ICtx;
  assert.equal(((await findOp('courses')!.run(admin, { q: '10201' })) as { found: number }).found, 1);
});

test('커넥터·키 화면 글이 닫힌 쓰기와 키 기간대로(38회차 R38U-3)', () => {
  assert.doesNotMatch(MCP_INSTRUCTIONS, /사용자 확인 뒤에만 부르세요|회람 확인/);
  assert.match(MCP_INSTRUCTIONS, /읽기 도구만/);
  const page = connectHtml(false, { pendingId: 'p', name: '가상선생', email: 't@x.kr' });
  assert.doesNotMatch(page, /채팅 보내기·예약·투표처럼 바꾸거나 보내는 일은/);
  assert.match(page, /읽기만 합니다/);
  assert.match(page, /2월 마지막 날/);
  assert.doesNotMatch(findOp('room-mine')!.summary, /room-cancel/);
  // 새 키 상자: 지금(시험 시계 2026-12-17) 만든 키의 마지막 날
  assert.match(setupDoneHtml(false, { key: 'rst_x' }), /2027-02-28\)까지 쓸 수 있습니다/);
});

test('보고서 올리기: 이름이 약하게 맞은 파일은 미리보기에 check로 알리고, confirm에 적은 것만 올림(12회차 R12C-11·R11C-8)', async () => {
  // 지어낸 학생·담임. Graph는 부르지 않는다(올릴 것이 없으면 그 앞에서 400)
  const ctx = {
    keyRole: 'teacher',
    access: { admin: false, myClasses: [], myHomerooms: [] },
    data: {
      settings: {},
      students: [
        { grade: 1, cls: 1, num: 1, name: '하늘' },
        { grade: 1, cls: 1, num: 2, name: '가나다' }
      ],
      homerooms: [{ grade: 1, cls: 1, teacherName: '가상담임' }]
    }
  } as unknown as ICtx;
  const file = (name: string): { name: string; base64: string } => ({ name, base64: Buffer.from('보고서').toString('base64') });
  const op = findOp('report-upload')!;
  const pv = (await op.run(ctx, { activity: '시험 활동', preview: true, files: [file('하늘 보고서.txt'), file('10102 가나다 보고서.txt')] })) as {
    classes: { class: string; files: number }[];
    check?: { file: string; confirmAs: string; class: string; students: string[]; why: string }[];
  };
  // 미리보기: 두 파일 다 반은 정해지지만, 약하게 맞은 하나는 check
  assert.equal(pv.classes[0].files, 2);
  assert.equal(pv.check!.length, 1);
  assert.equal(pv.check![0].file, '하늘 보고서.txt');
  assert.equal(pv.check![0].confirmAs, '하늘 보고서.txt');
  assert.equal(pv.check![0].class, '1-1');
  assert.deepEqual(pv.check![0].students, ['10101 하늘']);
  assert.match(pv.check![0].why, /이름이 약하게 맞음/);
  // 실제로 올릴 때 confirm이 없으면 넣지 않는다(이것뿐이면 400)
  await assert.rejects(
    () => op.run(ctx, { activity: '시험 활동', files: [file('하늘 보고서.txt')] }),
    (e: Error & { status?: number }) => e.status === 400 && /확인이 필요한 파일 1개\(하늘 보고서.txt\)/.test(e.message) && /confirm/.test(e.message)
  );
  // 나누기 규칙: confirm에 든 것(파일 이름 또는 원래 경로)만, 확인이 필요 없는 것은 그대로
  const items = [
    { fileName: '하늘 보고서.txt', source: '1반/하늘 보고서.txt', reason: 'name-weak' as const },
    { fileName: '10102 가나다.txt', source: '10102 가나다.txt', reason: 'id' as const },
    { fileName: '10199 누구.txt', source: '10199 누구.txt', reason: 'id-unknown' as const },
    { fileName: '10101 둘.txt', source: '10101 둘.txt', reason: 'id-dup' as const }
  ];
  const none = uploadChecks(items, []);
  assert.deepEqual(none.ok.map((i) => i.fileName), ['10102 가나다.txt']);
  assert.deepEqual(none.held.map((h) => h.item.fileName), ['하늘 보고서.txt', '10199 누구.txt', '10101 둘.txt']);
  const some = uploadChecks(items, ['1반/하늘 보고서.txt', '10101 둘.txt']);
  assert.deepEqual(some.ok.map((i) => i.fileName), ['하늘 보고서.txt', '10102 가나다.txt', '10101 둘.txt']);
  assert.deepEqual(some.held.map((h) => h.item.fileName), ['10199 누구.txt']);
  // 13회차 R13C-8: 확인은 항목 하나 단위. zip 이름만으로는 아무것도 확인되지 않고, 같은 이름이 여럿이면 원래 경로로만
  const zipped = [
    { fileName: '보고서.hwp', source: '2반.zip › 가/보고서.hwp', reason: 'name-weak' as const },
    { fileName: '보고서.hwp', source: '2반.zip › 나/보고서.hwp', reason: 'name-weak' as const },
    { fileName: '하늘.hwp', source: '2반.zip › 하늘.hwp', reason: 'name-weak' as const }
  ];
  assert.equal(uploadChecks(zipped, ['2반.zip']).ok.length, 0);
  assert.equal(uploadChecks(zipped, ['보고서.hwp']).ok.length, 0);
  const one = uploadChecks(zipped, ['2반.zip › 나/보고서.hwp', '하늘.hwp']);
  assert.deepEqual(one.ok.map((i) => i.source), ['2반.zip › 나/보고서.hwp', '2반.zip › 하늘.hwp']);
  assert.deepEqual(one.held.map((h) => [h.item.source, h.sameName]), [['2반.zip › 가/보고서.hwp', true]]);
});

// ── 개인정보 지침(docs/api-privacy-policy.md, 2026-12-17 관리자 결정) ──
// 이 시험이 실패하면 api.yml 배포가 멈춘다. 지침을 느슨하게 하려면 관리자와 먼저 상의하고 지침 글과 privacyPolicy.ts를 함께 고친다.

function policyDocText(): string {
  for (const p of [PRIVACY_POLICY_DOC, `../${PRIVACY_POLICY_DOC}`, `../../${PRIVACY_POLICY_DOC}`]) if (existsSync(p)) return readFileSync(p, 'utf8');
  throw new Error(`지침 글(${PRIVACY_POLICY_DOC})을 찾지 못함`);
}

test('개인정보 지침: 모든 작업이 허용 목록에 있고, 금지 작업은 다시 만들지 않음', () => {
  for (const op of OPS) assert.ok(policyAllows(op.name), `'${op.name}' 작업이 개인정보 지침 허용 목록(privacyPolicy.ts POLICY_OPS)에 없음. 지침 글 표에 먼저 적고 관리자와 확인한 뒤 넣을 것`);
  for (const n of Object.keys(POLICY_OPS)) assert.ok(findOp(n), `허용 목록의 '${n}' 작업이 없음(지운 작업은 목록에서도 뺌)`);
  for (const n of FORBIDDEN_OPS) {
    assert.equal(findOp(n), undefined, `금지 작업 '${n}'을 다시 만듦`);
    assert.equal(policyAllows(n), false, n);
  }
  // 이름을 바꿔 다시 만든 금지 작업도 잡히게: 요약·인자에 학생 계정·비밀번호·채팅 읽기 말이 없어야 함
  for (const op of OPS) {
    const text = `${op.summary} ${JSON.stringify(op.params || {})}`;
    assert.doesNotMatch(text, /비밀번호|password|센스쿨 계정|senAccount|MS 계정|채팅 (내용|읽기)|chat messages/i, `${op.name}: 학생 계정·비밀번호·채팅 읽기를 다루는 작업으로 보임`);
  }
});

test('개인정보 지침: 선생님용 키·키 없이 보이는 안내·Claude 커넥터 도구는 지침이 허락한 읽기 작업만', () => {
  for (const n of TEACHER_KEY_OPS) {
    assert.ok(POLICY_OPS[n], `${n}: 지침에 없음`);
    assert.equal(POLICY_OPS[n].teacherKey, true, `${n}: 지침에서 선생님용 키로 열지 않기로 한 작업을 TEACHER_KEY_OPS에 넣음`);
    assert.notEqual(POLICY_OPS[n].student, 'files', n);
  }
  assert.equal(WRITES_CLOSED, true, '쓰기 작업은 승인 단계가 생길 때까지 닫혀 있어야 함(지침 3번)');
  const pub = publicOps();
  for (const o of pub) {
    assert.ok(POLICY_OPS[o.name] && POLICY_OPS[o.name].teacherKey, o.name);
    assert.ok(!o.write, `${o.name}: 쓰기 작업이 안내에 나옴`);
  }
  const tools = toolsOf(pub as never).map((t) => String(t.name));
  assert.deepEqual(tools.slice().sort(), pub.map((o) => o.name).sort());
  for (const t of tools) assert.ok(policyAllows(t) && FORBIDDEN_OPS.indexOf(t) < 0, t);
  // 지침에 없는 작업은 어떤 키·어떤 계정으로도 403
  const sneaky = { name: 'student-accounts', summary: '', level: 'teacher' as const, run: async () => [] };
  for (const ctx of [fakeCtx('teacher', true), fakeCtx('admin', true)]) assert.equal(opAllowed(ctx, sneaky).ok, false);
});

test('개인정보 지침: 지침 글과 코드가 같은 내용(작업 표·금지 작업·금지 칸·마지막 고친 날)', () => {
  const doc = policyDocText();
  assert.ok(doc.indexOf(`마지막 고친 날: ${PRIVACY_POLICY_DATE}`) >= 0, '지침 글의 마지막 고친 날이 privacyPolicy.ts와 다름');
  for (const n of Object.keys(POLICY_OPS)) assert.ok(doc.indexOf(`\`${n}\``) >= 0, `지침 글 표에 '${n}'이 없음`);
  for (const n of FORBIDDEN_OPS) assert.ok(doc.indexOf(`\`${n}\``) >= 0, `지침 글에 금지 작업 '${n}'이 없음`);
  for (const f of FORBIDDEN_FIELDS) assert.ok(doc.indexOf(`\`${f}\``) >= 0, `지침 글에 금지 칸 '${f}'이 없음`);
  assert.match(doc, /사용자가 시켜도/);
  assert.match(doc, /학년도/);
});

test('개인정보 지침: 마지막 검사는 금지 칸을 지우고, 학생은 번호만 남기고, 학생 이름·계정을 가림(값은 남기지 않음)', () => {
  // 이름·계정은 모두 지어낸 것
  const people = peopleOf({
    students: [
      { name: '가상학생01', email: '26_10101@x.kr', senAccount: 'senx01' },
      { name: '나리', formalName: 'Nari Kim' },
      { name: '가상선생' }
    ],
    homerooms: [{ teacherName: '가상선생' }]
  });
  const g = privacyGuard(
    {
      list: [{ grade: 1, cls: 1, num: 1, name: '가상학생01', email: '26_10101@x.kr' }],
      courses: [{ id: '10101', class: '1-1', num: 1, courses: [{ subject: '물리학', teacher: '가상선생' }], displayName: 'x' }],
      password: 'p',
      nested: { deep: [{ senAccount: 'senx01', ok: 1 }] },
      note: '가상학생01 보고서, 문의 26_10102@x.kr, 센스쿨 senx01',
      who: '나리',
      plain: '나리꽃 사진',
      teacher: '가상선생',
      formal: 'Nari Kim 제출'
    },
    people
  );
  const v = g.value as Record<string, unknown>;
  const text = JSON.stringify(v);
  assert.doesNotMatch(text, /가상학생01|26_1010|senx01|Nari Kim|"password"|displayName/);
  assert.deepEqual(v.list, [{ grade: 1, cls: 1, num: 1 }]);
  assert.deepEqual(Object.keys((v.courses as Record<string, unknown>[])[0]).sort(), ['class', 'courses', 'id', 'num']);
  assert.equal(v.who, '○○○', '두 글자 이름은 값 전체가 그 이름일 때 가림');
  assert.equal(v.plain, '나리꽃 사진', '두 글자 이름은 다른 낱말 안에서는 가리지 않음');
  assert.equal(v.teacher, '가상선생', '학생과 이름이 같은 선생님 이름은 가리지 않음');
  assert.equal(g.removedFields, 2);
  assert.equal(g.trimmedStudents, 2);
  assert.ok(g.maskedText >= 5, String(g.maskedText));
  for (const k of STUDENT_SAFE_FIELDS) assert.ok(FORBIDDEN_FIELDS.indexOf(k) < 0, k);
  // 지침대로 만든 답은 아무것도 바뀌지 않음
  const clean = { class: '1-1', students: 30, activities: [{ name: '탐구 보고서', submitted: [1, 2], fileCount: 2 }], list: [{ grade: 1, cls: 1, num: 3 }] };
  const same = privacyGuard(clean, people);
  assert.deepEqual(same.value, clean);
  assert.equal(same.removedFields + same.trimmedStudents + same.maskedText, 0);
});

test('개인정보 지침: 학생 정보를 다루는 작업의 실제 답은 마지막 검사에서 고칠 것이 없음(번호만)', async () => {
  const s1 = { id: '10101', grade: 1, cls: 1, num: 1, name: '가상학생01', email: '26_10101@x.kr', senAccount: 'senx01', courses: [] as unknown[] };
  const s2 = { id: '10102', grade: 1, cls: 1, num: 2, name: '가상학생02', email: '26_10102@x.kr', courses: [] as unknown[] };
  const course = { key: 'k', grade: 1, block: 'A', section: 1, subject: '물리학', short: '물리', teacher: '가상선생', room: '101', course: '', remark: '', students: [s1, s2] };
  s1.courses.push(course);
  s2.courses.push(course);
  const data = {
    settings: {},
    me: { displayName: '가상선생', userPrincipalName: 't@x.kr' },
    students: [s1, s2],
    homerooms: [],
    timetable: { courses: [course], students: [s1, s2], byId: { '10101': s1, '10102': s2 }, unmatchedRows: 0, emptyRows: 0, warnings: [] }
  };
  const ctx = { keyRole: 'teacher', access: { admin: false, myClasses: [], myHomerooms: [] }, data } as unknown as ICtx;
  const people = peopleOf(data);
  for (const args of [{ grade: 1, withStudents: true }, { q: '10101' }, { q: '1-1-2' }, { mine: true }]) {
    const out = await findOp('courses')!.run(ctx, args);
    const g = privacyGuard(out, people);
    assert.equal(g.removedFields + g.trimmedStudents + g.maskedText, 0, `courses ${JSON.stringify(args)}: 지침에 어긋난 칸·글이 있음`);
  }
  const ov = await findOp('course-overview')!.run(ctx, { grade: 1 });
  const g2 = privacyGuard(ov, people);
  assert.equal(g2.removedFields + g2.trimmedStudents + g2.maskedText, 0, 'course-overview');
});

test('개인정보 지침: 진짜 작업 경로(API·커넥터)에서 마지막 검사가 학생 계정을 가림', async () => {
  const base = realPathHooks({ admin: false, roster: true });
  const hooks = {
    ...base,
    ctxFor: async (role: 'admin' | 'teacher') => {
      const c = (await base.ctxFor!(role, 'h', undefined as never)) as unknown as { data: Record<string, unknown> };
      c.data.students = [{ id: '10101', grade: 1, cls: 1, num: 1, name: '가상학생01', email: '26_10101@x.kr' }];
      // 지침을 어긴 자료가 들어온 경우: 담임 칸에 학생 계정
      c.data.homerooms = [{ grade: 1, cls: 1, teacherName: '가상선생', teacherEmail: '26_10101@x.kr' }];
      return c as unknown as ICtx;
    }
  };
  const errs: string[] = [];
  const realErr = console.error;
  console.error = (...a: unknown[]) => void errs.push(a.map(String).join(' '));
  try {
    await serve(hooks, async (b) => {
      const t = String((await browserLogin(b, { label: '피클' })).key);
      const r = await getOp(b, t, 'homerooms');
      assert.equal(r.status, 200);
      const text = JSON.stringify(r.body);
      assert.doesNotMatch(text, /26_10101/);
      assert.match(text, /○○○|학생 계정/);
      assert.match(text, /가상선생/, '선생님 이름은 그대로');
    });
  } finally {
    console.error = realErr;
  }
  const line = errs.find((l) => l.indexOf('개인정보 지침: homerooms') >= 0);
  assert.ok(line, errs.join('\n'));
  assert.doesNotMatch(line!, /26_10101|가상학생/, '기록에 값을 찍지 않음');
});
