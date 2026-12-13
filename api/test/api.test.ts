/* API 서버 시험: node api/test/run.mjs */
import { test } from 'node:test';
import * as assert from 'node:assert/strict';
import { mkdtempSync } from 'fs';
import { tmpdir } from 'os';
import { join } from 'path';
import { AddressInfo } from 'net';
import { createHmac } from 'crypto';
import { hashKey, newApiKey, newTokenKey, roleOfKey, seal, tokenKeyFrom, unseal } from '../src/secret';
import { DirStore, parseConnectionString, sharedKeySignature } from '../src/blob';
import { KeyBook } from '../src/keys';
import { createServer } from '../src/server';
import { OPS, TEACHER_KEY_OPS, opAllowed, findOp } from '../src/ops';
import { featureOpen, ICtx } from '../src/context';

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
  await book.rotate(f.hash, f.record, 'rt2');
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
    access: { admin, classChange: false, duty: false, m365: false, training: false, myClasses: [] },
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
  const ctx = fakeCtx('teacher', false, { chat: { mode: 'admin' } });
  assert.equal(featureOpen(ctx, 'chat'), false);
  assert.equal(opAllowed(ctx, findOp('send-chat')!).ok, false);
  // 기본값이 관리자만인 기능(특별실)
  assert.equal(opAllowed(fakeCtx('teacher', false), findOp('room-book')!).ok, false);
  assert.equal(opAllowed(fakeCtx('teacher', false, { rooms: { mode: 'all' } }), findOp('room-book')!).ok, true);
  // 관리자는 다 열림
  assert.equal(opAllowed(fakeCtx('teacher', true, { chat: { mode: 'admin' } }), findOp('send-chat')!).ok, true);
});

test('권한: 학적 변경·M365·관리 기능은 선생님용 키로 막힘(관리자 계정이어도)', () => {
  const fake = { name: 'x-enroll', summary: '', level: 'teacher' as const, feature: 'enrollment', run: async () => 1 };
  assert.equal(opAllowed(fakeCtx('teacher', true, { enrollment: { mode: 'all' } }), fake).ok, false);
  assert.equal(opAllowed(fakeCtx('admin', true), fake).ok, true);
  for (const f of ['m365', 'admin']) assert.equal(opAllowed(fakeCtx('teacher', true), { ...fake, feature: f }).ok, false, f);
  assert.ok(!OPS.some((o) => o.feature === 'enrollment' && o.level === 'teacher' && opAllowed(fakeCtx('teacher', true), o).ok));
});

test('새 작업은 기본으로 관리자용 키 전용(선생님용은 허용 목록만)', () => {
  const fresh = { name: 'brand-new', summary: '', level: 'teacher' as const, run: async () => 1 };
  assert.equal(opAllowed(fakeCtx('teacher', true), fresh).ok, false);
  assert.equal(opAllowed(fakeCtx('admin', false), fresh).ok, true);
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
  for (const n of ['send-chat', 'poll-vote', 'circular-confirm', 'room-book', 'room-cancel', 'admin-key-revoke']) assert.equal(findOp(n)!.write, true, n);
});

async function withServer(fn: (base: string, calls: { op: string; args: unknown }[]) => Promise<void>, kind: 'admin' | 'teacher' = 'teacher', reject?: string): Promise<void> {
  const st = store();
  const calls: { op: string; args: unknown }[] = [];
  let polls = 0;
  const srv = createServer({
    store: st,
    tokenKey: tk(),
    auth: { tenantId: 't', clientId: 'c' },
    hooks: {
      startDeviceCode: async () => ({ device_code: 'dev', user_code: 'ABCD', verification_uri: 'https://microsoft.com/devicelogin', expires_in: 900, interval: 5, message: '' }),
      pollDeviceCode: async (_c, code) => {
        assert.equal(code, 'dev');
        return ++polls < 2 ? 'pending' : { access_token: 'x.e30.y', refresh_token: 'rt', expires_in: 3600 };
      },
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

const j = async (r: Promise<Response>): Promise<{ status: number; body: Record<string, unknown> }> => {
  const x = await r;
  return { status: x.status, body: (await x.json()) as Record<string, unknown> };
};
const post = (u: string, b: unknown, key?: string): Promise<Response> =>
  fetch(u, { method: 'POST', headers: { 'Content-Type': 'application/json', ...(key ? { Authorization: `Bearer ${key}` } : {}) }, body: JSON.stringify(b) });

test('키 만들기 흐름과 키로 부르기', async () => {
  await withServer(async (base, calls) => {
    const s = await j(post(`${base}/setup/start`, { kind: 'teacher', label: '피클', mode: 'device' }));
    assert.equal(s.status, 200);
    assert.equal(s.body.userCode, 'ABCD');
    const p1 = await j(post(`${base}/setup/poll`, { flowId: s.body.flowId }));
    assert.equal(p1.body.pending, true);
    const p2 = await j(post(`${base}/setup/poll`, { flowId: s.body.flowId }));
    const key = String(p2.body.key);
    assert.match(key, /^rst_/);
    // 한 번 쓴 로그인 과정은 다시 못 씀
    assert.equal((await j(post(`${base}/setup/poll`, { flowId: s.body.flowId }))).status, 404);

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
    const s = await j(post(`${base}/setup/start`, { kind: 'admin', mode: 'device' }));
    await j(post(`${base}/setup/poll`, { flowId: s.body.flowId }));
    const p = await j(post(`${base}/setup/poll`, { flowId: s.body.flowId }));
    assert.match(String(p.body.key), /^rst_/);
    assert.equal(p.body.choose, undefined);
    // 고르기 단계는 관리자만 받는 id가 있어야 함
    const c = await j(post(`${base}/setup/choose`, { pendingId: 'AAAAAAAAAAAAAAAAAAAAAA', kind: 'admin' }));
    assert.equal(c.status, 404);
    assert.equal(c.body.key, undefined);
  });
});

test('명단에 없으면 키를 못 만듦', async () => {
  await withServer(
    async (base) => {
      const s = await j(post(`${base}/setup/start`, { mode: 'device' }));
      await j(post(`${base}/setup/poll`, { flowId: s.body.flowId }));
      const p = await j(post(`${base}/setup/poll`, { flowId: s.body.flowId }));
      assert.equal(p.status, 403);
      assert.equal(p.body.key, undefined);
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
    assert.match(await g.text(), /send-chat/);
    const o = (await (await fetch(`${base}/openapi.json`)).json()) as { paths: Record<string, unknown> };
    assert.ok(o.paths['/v1/ops/send-chat']);
  });
});
