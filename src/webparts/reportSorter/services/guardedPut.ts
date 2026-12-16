import { Graph, IDriveItem, isStatus, outcomeUnknown, readbackSleep } from './graph';
import { sameEtag } from './dutyRemind';

/** 그사이 다른 곳이 파일을 고침(내가 쓴 내용이 아님) */
export const PUT_CONFLICT = 'conflict';

/**
 * 판(If-Match)을 건 파일 덮어쓰기(R16C-3: 우리 반 학생 정보·동아리 파일, 연수 제출 기록).
 * Graph가 저절로 다시 보내지 않게 하고(noRetry), 412나 결과 모름(5xx·끊김·시간 초과)이면 지금 파일을 다시 읽어 판정한다.
 * 그냥 다시 보내면 첫 저장이 실제로 들어간 뒤의 두 번째 저장이 412가 되어 '그사이 다른 곳이 고침'으로 잘못 읽힌다.
 *  - 지금 내용이 내가 쓴 것과 같으면(same) 성공: 늦게 들어간 내 저장이다. 다시 읽은 항목 정보를 돌려준다
 *  - 결과 모름인데 판이 그대로면 아직 들어가지 않았다: 같은 판으로 다시 보낸다(tries번까지)
 *  - 그 밖(내용이 다름)은 그사이 다른 곳이 고침 → PUT_CONFLICT(남의 저장을 덮지 않음)
 * 다시 읽기마저 실패하거나 결과 모름인데 판을 알 수 없으면: 결과 모름이면 그 오류를 그대로 던지고(부른 쪽은 저장됐는지 모른다고 알림), 412면 예전처럼 PUT_CONFLICT(덮지 않음)
 */
export async function putIfSame(
  graph: Pick<Graph, 'call'>,
  driveId: string,
  itemId: string,
  buf: ArrayBuffer,
  eTag: string,
  same: (now: ArrayBuffer) => boolean | Promise<boolean>,
  tries: number = 3
): Promise<IDriveItem | typeof PUT_CONFLICT> {
  let lastUnknown: unknown;
  const path = `/drives/${driveId}/items/${itemId}`;
  for (let i = 0; i < Math.max(1, tries); i++) {
    let err: unknown;
    try {
      // 예전처럼 한 번에 올린다(같은 길·같은 크기 한도). 다만 저절로 다시 보내지 않는다
      return await graph.call<IDriveItem>('PUT', `${path}/content`, buf, { 'If-Match': eTag }, undefined, undefined, { noRetry: true });
    } catch (e) {
      err = e;
    }
    const unknown = outcomeUnknown(err);
    if (!unknown && !isStatus(err, 412)) throw err;
    if (unknown) {
      lastUnknown = err;
      await readbackSleep(0);
    }
    // 412인데 다시 읽지 못하면 예전처럼 충돌(덮지 않음). 결과 모름인데 다시 읽지 못하면 그 오류(저장됐는지 모름)
    let meta: IDriveItem;
    let now: ArrayBuffer;
    try {
      meta = await graph.call<IDriveItem>('GET', path);
      // 판을 알 수 없으면 내 저장이 닿았는지도, 남이 고쳤는지도 판정할 수 없다: 결과 모름 오류 그대로(아래 catch)
      if (unknown && !(meta && meta.eTag)) throw err;
      // 판이 그대로면 내 저장은 닿지 않았다: 같은 판으로 다시
      if (unknown && sameEtag(meta.eTag, eTag)) continue;
      now = await graph.call<ArrayBuffer>('GET', `${path}/content`, undefined, undefined, undefined, true);
    } catch {
      if (unknown) throw err;
      return PUT_CONFLICT;
    }
    if (await same(now)) return meta;
    return PUT_CONFLICT;
  }
  throw lastUnknown;
}

/** JSON 파일 내용이 obj와 같은가(연수 제출 기록 등) */
export function sameJsonContent(buf: ArrayBuffer, obj: unknown): boolean {
  try {
    // 받는 쪽이 이미 JSON으로 풀어 준 경우도 있다(downloadItem). 다른 창(realm)의 ArrayBuffer도 받게 instanceof 대신 byteLength로 본다
    if (!buf || typeof (buf as ArrayBuffer).byteLength !== 'number') return JSON.stringify(buf) === JSON.stringify(obj);
    const text = new TextDecoder('utf-8').decode(new Uint8Array(buf)).replace(/^﻿/, '').trim();
    return !!text && JSON.stringify(JSON.parse(text)) === JSON.stringify(obj);
  } catch {
    return false;
  }
}
