#!/bin/sh
# Azure Functions 사용자 지정 처리기 시작(Flex 사용량 이미지에는 Node가 없을 수 있음).
# 1) 함께 올린 bin/node가 있으면 /tmp로 복사해 실행 권한을 주고 쓴다(패키지는 읽기 전용으로 붙음)
# 2) 없으면 이미지의 node
cd "$(dirname "$0")"
# 한국 시각(서버 코드도 맨 앞에서 맞추지만, 처음부터 맞춰 둔다)
export TZ=Asia/Seoul
if [ -f bin/node ]; then
  rm -f /tmp/rs-node-* 2>/dev/null
  N=/tmp/rs-node-$$
  cp bin/node "$N" && chmod 755 "$N" && exec "$N" server.js
  echo "[rs-api] bin/node를 실행하지 못했습니다" >&2
fi
if command -v node >/dev/null 2>&1; then exec node server.js; fi
echo "[rs-api] node를 찾지 못했습니다" >&2
exit 1
