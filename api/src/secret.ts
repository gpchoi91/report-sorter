/**
 * 접속 키·토큰 암호화(Node 기본 crypto만 사용).
 * - 접속 키는 서버에 해시(SHA-256)만 둔다. 키 원문은 만들 때 한 번만 보여 준다.
 * - Microsoft 로그인 유지용 리프레시 토큰은 AES-256-GCM으로 암호화해 둔다(열쇠: 함수 앱 환경 변수 RS_TOKEN_KEY).
 */
import { createCipheriv, createDecipheriv, createHash, randomBytes, timingSafeEqual } from 'crypto';

export type KeyRole = 'admin' | 'teacher';

const PREFIX: Record<KeyRole, string> = { admin: 'rsa_', teacher: 'rst_' };

/** 새 접속 키(관리자 rsa_…, 선생님 rst_…). 43자 무작위(256비트) */
export function newApiKey(role: KeyRole): string {
  return PREFIX[role] + randomBytes(32).toString('base64url');
}

/** 키 모양만 보고 종류(틀린 모양이면 undefined) */
export function roleOfKey(key: string): KeyRole | undefined {
  if (!/^rs[at]_[A-Za-z0-9_-]{43}$/.test(key)) return undefined;
  return key.startsWith('rsa_') ? 'admin' : 'teacher';
}

export function hashKey(key: string): string {
  return createHash('sha256').update(key, 'utf8').digest('hex');
}

export function sameText(a: string, b: string): boolean {
  const x = Buffer.from(a);
  const y = Buffer.from(b);
  return x.length === y.length && timingSafeEqual(x, y);
}

/** RS_TOKEN_KEY(base64, 32바이트)를 읽는다. 없거나 틀리면 undefined */
export function tokenKeyFrom(value: string | undefined): Buffer | undefined {
  if (!value) return undefined;
  try {
    const b = Buffer.from(value.trim(), 'base64');
    return b.length === 32 ? b : undefined;
  } catch {
    return undefined;
  }
}

/** 새 RS_TOKEN_KEY 값(설정 안내용) */
export function newTokenKey(): string {
  return randomBytes(32).toString('base64');
}

export function seal(plain: string, key: Buffer): string {
  const iv = randomBytes(12);
  const c = createCipheriv('aes-256-gcm', key, iv);
  const body = Buffer.concat([c.update(plain, 'utf8'), c.final()]);
  return ['v1', iv.toString('base64url'), c.getAuthTag().toString('base64url'), body.toString('base64url')].join('.');
}

export function unseal(sealed: string, key: Buffer): string {
  const [v, iv, tag, body] = sealed.split('.');
  if (v !== 'v1' || !iv || !tag || body === undefined) throw new Error('암호화된 값의 모양이 맞지 않습니다.');
  const d = createDecipheriv('aes-256-gcm', key, Buffer.from(iv, 'base64url'));
  d.setAuthTag(Buffer.from(tag, 'base64url'));
  return Buffer.concat([d.update(Buffer.from(body, 'base64url')), d.final()]).toString('utf8');
}

/** 짧은 무작위 id(로그인 진행 표시 등) */
export function newId(): string {
  return randomBytes(18).toString('base64url');
}
