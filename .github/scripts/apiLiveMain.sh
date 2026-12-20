#!/usr/bin/env bash
# API 운영 배포(api.yml production) 직전 확인(39회차 R39C-2).
#
#   bash .github/scripts/apiLiveMain.sh <이 실행의 운영 버전> <이 실행의 운영 커밋>
#
# 옛 'API 서버(피클 연결)' 실행을 Actions에서 Re-run하면 그 실행의 커밋·워크플로로 다시 돈다.
# 그 실행의 운영 기록(deploy/production-version)·지침으로만 보면, 그 뒤 되돌리기·다른 운영 배포가 있었거나
# main 지침이 더 엄해졌어도 옛 API를 다시 올리게 된다. 그래서 지금 main을 따로 받아(refs/remotes/live/main)
#  ① 지금 main의 운영 기록이 이 실행의 운영 버전·커밋과 같은지
#  ② 그 커밋의 API가 지금 main의 개인정보 지침(지금 main의 api/src/privacyPolicy.ts·검사 스크립트)을 지키는지
# 를 본다. 받지 못하거나 읽지 못하면 멈춘다(올리지 않는 쪽).
# checkout은 Re-run 때 origin/main을 그 실행의 옛 커밋으로 맞춰 두므로 origin/main이 아니라 따로 받는다(pages.yml과 같은 까닭, 19회차 R19F-1).
# LIVE_OUT에 파일 이름을 주면 통과했을 때 그 커밋의 작업 목록(ops=)과 지금 지침의 금지 작업(forbidden=)을 덧붙인다(배포 확인 단계가 씀).
# 찍는 글에는 버전·커밋·작업 이름만(학생 정보 없음).
set -uo pipefail

ver="${1:-}"
sha="${2:-}"
summary="${GITHUB_STEP_SUMMARY:-/dev/null}"
stop() {
  echo "::error::$1"
  echo "- ⛔ API 운영 배포 멈춤: $2 지금 운영 API는 그대로입니다." >> "$summary"
  exit 1
}

[ -n "$ver" ] && [ -n "$sha" ] || stop "이 실행의 운영 버전·커밋을 읽지 못해 올리지 않습니다. Actions › 운영 배포 / 되돌리기로 올려 주세요." "이 실행의 운영 버전을 읽지 못함."

if ! fetch_err="$(git fetch --no-tags --quiet --refmap= origin +refs/heads/main:refs/remotes/live/main 2>&1)"; then
  printf '%s\n' "$fetch_err"
  why="$(printf '%s' "$fetch_err" | grep -v '^[[:space:]]*$' | head -n 1 | tr -d '\r' || true)"
  stop "지금 main을 받아 오지 못해(${why:-까닭 모름}) 이 실행이 가장 최근 운영 기록·개인정보 지침과 맞는지 확인할 수 없어 올리지 않습니다. 잠시 뒤 Actions › 운영 배포 / 되돌리기로 올려 주세요." "지금 main을 받아 오지 못함(${why:-까닭 모름})."
fi

main_line="$(git show refs/remotes/live/main:deploy/production-version 2>/dev/null || true)"
read -r main_ver main_sha <<< "$main_line" || true
if [ -z "${main_ver:-}" ] || [ -z "${main_sha:-}" ]; then
  stop "지금 main의 운영 기록(deploy/production-version)을 읽지 못해 올리지 않습니다. Actions › 운영 배포 / 되돌리기로 올려 주세요." "지금 main의 운영 기록을 읽지 못함."
fi
here="$(git rev-parse -q --verify "$sha^{commit}" 2>/dev/null || echo "$sha")"
want="$(git rev-parse -q --verify "$main_sha^{commit}" 2>/dev/null || echo "$main_sha")"
if [ "$main_ver" != "$ver" ] || [ "$want" != "$here" ]; then
  this="$ver (${here:0:7})"
  now="$main_ver (${want:0:7})"
  stop "이 실행의 운영 버전은 $this인데 지금 main의 운영 기록은 $now입니다. 이 실행 뒤 운영 기록이 바뀌어(되돌리기·다른 운영 배포. 승인이 늦은 실행이거나 Re-run한 옛 실행) 이 실행은 올리지 않습니다. 옛 실행은 Re-run하지 않습니다. 가장 최근 실행의 결과를 보고, API를 다시 올려야 하면 새로 실행합니다(Actions › 운영 배포 / 되돌리기, 또는 API 서버(피클 연결) › Run workflow에서 production)." "옛 실행(이 실행 $this, 지금 운영 기록 $now). Re-run하지 말고, 다시 올려야 하면 새로 실행합니다(운영 배포 / 되돌리기 또는 API 서버(피클 연결) › production)."
fi

# 지금 main의 지침·검사 스크립트로 본다(이 실행의 커밋이 옛 것이어도). 지금 main을 따로 꺼낸 작업 폴더에서 돌림
tmp="$(mktemp -d)"
live="$tmp/live"
cleanup() {
  git worktree remove --force "$live" > /dev/null 2>&1 || true
  rm -rf "$tmp"
  git worktree prune > /dev/null 2>&1 || true
}
trap cleanup EXIT
git worktree add --detach "$live" refs/remotes/live/main > /dev/null 2>&1 || stop "지금 main을 꺼내지 못해 개인정보 지침을 확인할 수 없어 올리지 않습니다. 잠시 뒤 Actions › 운영 배포 / 되돌리기로 올려 주세요." "지금 main을 꺼내지 못함."
if ! why="$(cd "$live" && node .github/scripts/apiPolicyGate.mjs "$here" 2>&1)"; then
  why="$(echo "$why" | sed '/^$/d' | paste -sd ';' - | sed 's/;/; /g')"
  stop "운영 버전 $ver 의 API는 지금 개인정보 지침(docs/api-privacy-policy.md)을 지키지 않아 올리지 않습니다: ${why:-지침 확인 실패}. API는 지금 운영 그대로 두고, 고친 새 버전을 운영에 올리세요." "$ver 의 API는 지금 개인정보 지침을 지키지 않음(${why:-지침 확인 실패})."
fi
if [ -n "${LIVE_OUT:-}" ]; then
  ops="$(cd "$live" && node .github/scripts/apiPolicyGate.mjs --ops "$here")" || stop "운영 버전 $ver 의 API 작업 목록을 읽지 못해 올리지 않습니다." "$ver 의 API 작업 목록을 읽지 못함."
  forbidden="$(cd "$live" && node .github/scripts/apiPolicyGate.mjs --forbidden)" || stop "지금 개인정보 지침의 금지 작업을 읽지 못해 올리지 않습니다." "지금 지침의 금지 작업을 읽지 못함."
  echo "ops=$ops" >> "$LIVE_OUT"
  echo "forbidden=$forbidden" >> "$LIVE_OUT"
fi
echo "지금 main의 운영 기록·개인정보 지침과 맞음: $ver (${here:0:7})"
