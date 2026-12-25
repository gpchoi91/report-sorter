#!/usr/bin/env bash
# 빠른 점검: 새로 받은 사본에서 이것 하나로 돈다(우분투, Node 22). 하나라도 실패하면 1로 끝난다.
# 웹 시험 전체(npx heft test --clean, 5분쯤, 메모리 8GB)는 느려서 여기 넣지 않고 PR 점검(check.yml)이 돌린다.
set -uo pipefail
cd "$(dirname "${BASH_SOURCE[0]}")/.." || exit 1

# package-lock.json이 바뀌면 다시 설치한다
stamp=node_modules/.check-lock
if ! cmp -s package-lock.json "$stamp"; then
  echo "== 꾸러미 설치"
  npm ci --no-audit --no-fund || { echo "실패: 꾸러미 설치"; exit 1; }
  cp package-lock.json "$stamp"
fi

failed=()
run() {
  echo "== $1"
  local name="$1"; shift
  "$@" || failed+=("$name")
}
run "API 타입" npx tsc -p api/tsconfig.json
run "API 시험(개인정보 지침 포함)" node api/test/run.mjs
run "API 묶기" node api/build.mjs
run "웹 묶기" npm run --silent web:build

if [ "${#failed[@]}" -gt 0 ]; then
  printf '실패: %s\n' "${failed[@]}"
  exit 1
fi
echo "빠른 점검 통과"
