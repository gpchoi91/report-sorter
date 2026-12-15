# 편의 기능 API (피클 연결)

피클 같은 AI 비서가 편의 기능 앱의 기능을 **선생님 본인 이름으로** 부를 수 있게 하는 HTTPS API입니다.
학교 Azure의 함수 앱(`daejin-rs-api`, Flex 사용량, 사용자 지정 처리기)에서 돕니다.

- 주소: `https://daejin-rs-api-gqgrdha3bvf9gge0.koreacentral-01.azurewebsites.net`
- 피클에게 줄 안내: `<주소>/guide` · 형식: `<주소>/openapi.json` · 키 만들기: `<주소>/setup`

## 키 두 가지

| 키 | 앞머리 | 열리는 것 | 만들 수 있는 사람 |
|---|---|---|---|
| 선생님용 | `rst_` | 선생님이 앱에서 쓰는 기능: 시간표·급식·학사일정, 선생님·학생 찾기, 채팅, 회람·투표, 지도 당번, 특별실, 연수 | 앱 선생님 명단에 있는 분 |
| 관리자용 | `rsa_` | 위에 더해 관리 작업(설정 보기, 사용 기록, 키 목록·지우기 등) | 앱 관리자만 |

- 키는 `/setup`에서 학교 Microsoft 계정으로 **브라우저 로그인**해 만듭니다. 키는 로그인한 그 브라우저 화면에만 나옵니다. 예전의 코드 로그인(장치 코드, `mode: device`·`/setup/poll`)은 2026-12-14에 껐습니다(410): 누구나 코드를 받아 선생님께 "이 코드를 넣어 주세요"라고 속이면 코드를 받은 쪽이 그 선생님의 키를 가져갈 수 있었기 때문입니다(장치 코드 피싱). 학교 조건부 액세스에서 장치 코드 흐름을 막아 두는 것도 권장합니다. 키 종류는 서버가 정합니다: 일반 선생님은 로그인하면 선생님용 키가 바로 나오고, 앱 관리자 계정만 로그인한 뒤 선생님용·관리자용을 고릅니다(고르기는 10분 안에, 한 번만). 그 계정 **본인으로** 움직이므로 앱에서 안 열린 기능은 API로도 안 열립니다.
- 관리자 작업은 부를 때마다 그 계정이 **지금도** 앱 관리자인지 앱 자료를 새로 읽어 확인합니다(10분 묶음 자료를 쓰지 않음).
- 선생님 명단도 키를 만들 때만이 아니라 **쓸 때** 봅니다(키마다 10분에 한 번). 전출·퇴직 등으로 명단에서 빠진 계정의 키는 403 `이 키를 만든 계정이 지금 앱 선생님 명단에 없습니다`. 명단을 못 읽고 앞서 확인한 적도 없으면 503. 앱 관리자는 관리자 판정으로 갈음합니다.
- 서버가 들고 있는 선생님 명단·시간표 캐시는 10분마다 비우고, `admin-reload`도 함께 비웁니다.
- 선생님용 키로는 **학적 변경**, 관리 탭, M365 간편 관리센터, 계정 만들기·바꾸기, 새 학년도 바꾸기, 실행기 작업, 학생 비밀번호 바꾸기를 할 수 없습니다. 학적 변경·M365·관리 기능은 서버가 기능 단위로 막습니다(`TEACHER_KEY_BLOCKED_FEATURES`). 그 선생님이 앱에서 담당자여도 마찬가지입니다.
- 서버는 키 원문을 저장하지 않습니다(SHA-256 해시만). Microsoft 로그인(리프레시 토큰)은 `RS_TOKEN_KEY`로 AES-256-GCM 암호화해 함수 앱 저장소(Blob `rs-api` 컨테이너)에 둡니다.
- 키가 새어 나간 것 같으면: 관리자용 키로 `admin-keys` → `admin-key-revoke`, 또는 그 키로 `DELETE /v1/key`(키 목록에 없어도 그 키 기록을 바로 지우고, 못 지우면 500으로 답함). Microsoft 계정 비밀번호를 바꾸거나 로그인 세션을 끊어도 키가 멈춥니다.
- **내 키 보기·지우기**: `/setup`의 `내 키 보기·지우기`로 로그인하면 내 계정으로 만든 키(커넥터 키 포함)와 만든 때·마지막으로 쓴 때를 보고 지울 수 있습니다. 명단에서 빠진 분도 자기 키는 지울 수 있게 이 로그인은 명단을 보지 않습니다. 새 키는 만들지 않습니다. Microsoft 계정 id(oid)가 적히기 전에 만든 옛 키는 메일 주소로 찾아 `예전 키(메일 주소로 찾음)`로 보이고, 그 키에 지금 로그인한 분의 id를 적지는 않습니다(그 메일이 나중에 다른 분께 배정되면 키를 넘겨받지 않게).
- `admin-keys`에는 키마다 **마지막으로 쓴 때**(`lastUsedAt`, 하루에 한 번 적음)가 나옵니다. 오래 안 쓴 키를 찾아 지울 때 씁니다.
- **목록에서 빠진 키**: 예전 경쟁 등으로 `keys/index.json`에 줄이 없는데 기록 파일(`keys/<해시>.json`)은 남은 키는 `admin-keys`에 안 나와 지울 수 없었습니다. 관리자용 키로 `admin-keys-reconcile`을 부르면 저장소의 `keys/`를 훑어 빠진 키(`orphans`)와 기록 없는 줄(`dangling`)을 알려 주고, `fix: true`면 빠진 키를 목록에 다시 넣고 기록 없는 줄을 지웁니다. 그다음 `admin-key-revoke`로 지우면 됩니다. 이때 오래된 로그인 진행 기록도 함께 정리합니다.
- 다 쓰지 않고 버려진 로그인 진행 기록(`flows/`, `pending/`, `oauth-codes/`, 봉인한 리프레시 토큰이 들어 있음)은 한 시간이 지나면 서버가 지웁니다(한 시간에 한 번, 로그인을 시작할 때).
- 키 목록(`keys/index.json`)은 Blob ETag(If-Match)로 고칩니다. 동시에 키를 만들거나 지워도(여러 인스턴스 포함) 줄이 사라지지 않고, 겹치면 다시 읽어 다시 씁니다.
- 시도 한도: 키 만들기·커넥터 연결은 주소마다 10분에 200번, 틀린 키는 10분에 100번. 주소는 `X-Forwarded-For`의 **마지막 값**(앞단 Azure가 붙인 값)으로 봅니다. 첫 값은 보내는 쪽이 마음대로 적을 수 있어 한도를 피하는 데 쓰일 수 있었고, 학교처럼 여러 선생님이 한 주소(NAT)로 나가는 곳을 생각해 한도를 넉넉히 했습니다.
- 날짜·요일·시각·학년도는 **한국 시각(Asia/Seoul)** 기준입니다. 함수 앱은 UTC로 돌지만 서버가 시작할 때 맨 먼저 시간대를 바꿉니다(`api/src/tz.ts`, `start.sh`의 `TZ`, 배포가 넣는 앱 설정 `TZ`).

## 앱에 새 기능이 생기면

API에 **저절로 들어가지 않습니다.** 앱의 흐름 상당 부분이 화면 코드에 있어서, 새 기능은 `api/src/ops.ts`에 작업으로 따로 만들어야 합니다.

1. `api/src/ops.ts`의 `OPS`에 작업 추가: 이름, 설명, 앱 기능 키(`feature`), 받는 값(`params`), 바꾸거나 보내면 `write: true`. 앱 `services`의 함수를 그대로 부르고, 화면 전용 코드(File, canvas, saveBlob)는 서버용으로 옮긴다.
2. **기본은 관리자용 키 전용.** 선생님께 열어도 된다고 정했을 때만 `TEACHER_KEY_OPS`에 이름을 넣는다. 학적 변경·M365·관리 기능은 넣어도 서버가 막는다(`TEACHER_KEY_BLOCKED_FEATURES`).
3. `api/test/api.test.ts`에 권한 시험 추가 → `node api/test/run.mjs`.
4. PR → 내 컴퓨터에서 `RS_APP_ENV=test`로 돌려 확인(아래 '개발', 테스트 함수 앱이 있으면 mode=test 배포도 됨) → 웹 운영 배포 뒤 Actions에서 production으로 배포(선생님 확인 뒤).

`/guide`와 `/openapi.json`은 `OPS`에서 저절로 만들어지므로 따로 고칠 필요가 없습니다.

## 부르는 법

```
GET  /v1/ops                     이 키로 쓸 수 있는 작업 목록
POST /v1/ops/<작업 이름>          본문: JSON 객체(받는 값). 읽기 작업은 GET ?이름=값 도 됨
헤더: Authorization: Bearer <키>   (또는 X-API-Key: <키>)
답:   { "ok": true, "result": ... } / { "ok": false, "error": "..." }
```

- **파일 보내기**(`report-upload`, `training-submit`): `files: [{ "name": "30415 홍길동.hwp", "base64": "..." }]`. 파일 하나 10MB, 모두 15MB, 20개(연수증은 10개)까지. 이 작업만 본문 21MB까지 받고, 나머지는 256KB.
- **비밀번호**(`class-password-reset`의 `password`)는 본문으로만. 주소(?password=)에 넣으면 실행하지 않고 400. 새 비밀번호는 어디에도 저장·기록하지 않고, 사용 기록에는 반과 바꾼 수만 남는다. 담임 반 학생만 바꿀 수 있고, **관리자용 키로만** 쓸 수 있다(선생님용 키는 403).

- **우리 반 › 수강·선생님**(`class-teachers`), **세특 부탁**(`class-setuk-asks`·`class-setuk-ask-delete`, 받은 분의 `setuk-asks-mine`·`setuk-ask-done`), **수업 조회 › 한눈에 보기**(`course-overview`), **지도 당번 › 당번표**(`duty-roster`, 달별 전체), **특별실 › 내 예약**(`room-mine`, 취소는 기존 `room-cancel`): 2026-12-13에 붙이고 선생님 확인 뒤 선생님용 키에도 엶. 단 세특 부탁 지우기(`class-setuk-ask-delete`)는 **관리자용 키로만**. 수강·선생님의 학생 수는 앱 학생 명단 기준이라, 전입·전출을 반영한 앱 화면과 한두 명 다를 수 있다.

- **오래 걸리는 작업**: 한 요청은 200초(`RS_OP_TIMEOUT_MS`)까지 기다리고, 넘기면 앞단(230초)이 끊기 전에 504로 답합니다. 서버가 Microsoft(Graph)를 부를 때는 앱보다 짧은 한도를 씁니다(호출 하나 45초, 요청 과다 대기는 한 번 20초·합 60초까지, `API_GRAPH_LIMITS`). 학교 서버가 오래 바쁘면 기다리지 않고 오류로 답하니 잠시 뒤 다시 해 주세요.
  - **읽기 작업**은 받은 때부터 200초가 지나면(앞선 요청을 기다린 시간 포함) 더 Microsoft를 부르지 않고 멈춥니다(뒤 선생님 요청이 줄에서 막히지 않게).
  - **쓰기 작업**은 504 뒤에도 서버에서 끝까지 합니다(보내다 말면 반쯤 보낸 채 남음). 504를 받았거나, 답을 받기 전에 연결이 끊긴 쓰기(부르는 쪽 시간 제한이 더 짧거나 망이 끊김)를 같은 키·같은 작업·같은 값으로 다시 보내면, 그 작업이 **아직 도는 중이거나 끝난 지 2분 안**일 때만 새로 하지 않고 그 결과를 한 번 돌려줍니다(채팅·업로드가 두 번 되지 않게, 답에 `X-RS-Replayed: 1` 머리글). 끝나고 2분이 지나 같은 값을 보내면, 또 그 밖에 같은 값을 두 번 보내면 일부러 두 번 보낸 것(같은 채팅 다시 보내기 등)으로 보고 두 번 합니다(R4F-13, 앱 설정 `RS_LATE_KEEP_MS`로 바꿀 수 있음). 더 길게 확실히 막으려면 `Idempotency-Key`를 붙이세요. `Idempotency-Key: <값>` 헤더를 주면 그 값으로 24시간 같은 결과를 돌려줍니다(도는 중이면 그 결과를 기다림, 실패는 기억하지 않음).
- 401은 키가 없거나 지워졌거나 Microsoft 로그인이 만료된 것입니다(키를 다시 만들어 주세요). 403에 `선생님 명단에 없습니다`가 나오면 명단을 확인하세요.

작업 목록과 받는 값은 `/guide`에 늘 최신으로 나옵니다. `/guide`에서 선생님용 키로 못 쓰는 작업에는 `[관리자용 키]`가 붙습니다.

## Claude 커넥터로 연결 (MCP)

Claude(claude.ai·데스크톱·모바일 앱)에서 키를 붙여 넣지 않고 **학교 계정 로그인만으로** 이 API를 쓰는 길입니다.

- 주소: `<주소>/mcp` (Streamable HTTP, JSON-RPC). Claude 설정 › 커넥터 › **사용자 지정 커넥터 추가**에 이 주소만 넣으면 됩니다.
- 로그인: Claude가 OAuth(인증 코드 + PKCE S256, 동적 클라이언트 등록)로 연결합니다. 학교 Microsoft 로그인 → 동의 화면(`연결하기`) → Claude로 돌아감. Microsoft 쪽은 `/setup/callback`을 그대로 쓰므로 **Entra 설정을 바꿀 필요가 없습니다.**
- 권한: 키와 같습니다. 일반 선생님은 선생님용, 앱 관리자는 동의 화면에서 선생님용·관리자용을 고릅니다. Claude가 코드를 토큰으로 바꿀 때(`/oauth/token`) 그 계정 이름으로 `커넥터` 키가 하나 생기고, Claude가 그 키를 토큰으로 씁니다. 같은 계정이 같은 Claude 클라이언트로 **다시 연결하면 예전 커넥터 키는 지웁니다**(다시 연결할 때마다 키가 쌓이지 않게). 동의만 하고 토큰을 받지 않으면 키는 생기지 않습니다.
- **Claude에서 커넥터를 지워도 서버의 키는 남습니다**(Claude가 알려 주지 않음). `/setup`의 `내 키 보기·지우기`나 `admin-key-revoke`로 지워 주세요.
- 로그인이 만료되거나(Microsoft 리프레시 토큰 만료·취소) 키가 지워지면 `/mcp`는 HTTP 401과 `WWW-Authenticate: Bearer error="invalid_token", …, resource_metadata=...`로 답합니다. 그러면 Claude가 다시 로그인을 띄웁니다(예전처럼 200 도구 오류로 답하면 커넥터를 지우고 다시 넣어야 했음).
- 연결 중 Microsoft 로그인을 취소하거나 실패하면 화면에 `Claude로 돌아가기`가 나오고 Claude에는 `access_denied`가 갑니다.
- 도구: 그 키로 쓸 수 있는 작업(`/v1/ops`와 같음)이 그대로 MCP 도구가 됩니다. 바꾸거나 보내는 작업(`write: true`)은 도구 설명에 "부르기 전에 사용자 확인"을 달고 `destructiveHint`로 표시합니다.
- 돌아갈 주소는 `https://claude.ai/api/mcp/auth_callback`, `https://claude.com/api/mcp/auth_callback`만 받습니다. 더 열려면 함수 앱 설정 `RS_MCP_REDIRECTS`(https, 쉼표로 구분).
- 안내 주소: `/.well-known/oauth-protected-resource`, `/.well-known/oauth-authorization-server`. 키 없이 `/mcp`를 부르면 401과 `WWW-Authenticate: Bearer resource_metadata=...`.
- 코드는 5분, 한 번만 쓸 수 있습니다. 클라이언트·돌아갈 주소·PKCE가 맞을 때만 코드를 씁니다(틀린 요청으로 코드가 타지 않음). 등록한 클라이언트는 Blob `oauth-clients/`, 코드는 `oauth-codes/`에 둡니다(리프레시 토큰은 암호화, 키 원문은 두지 않음).

## 테스트와 운영

함수 앱 설정 `RS_APP_ENV`가 `test`면 웹 테스트 주소와 같이 `(테스트)` 폴더·목록만 쓰고 채팅은 나에게만 갑니다(`testGuard`). `production`이면 운영과 같습니다. 배포할 때 고릅니다.
운영 함수 앱(`daejin-rs-api`)은 늘 `production`입니다. `test`는 **따로 만든 테스트 함수 앱**에만 올라갑니다(아래 '배포').

## 배포

Actions › **API 서버(피클 연결)** › Run workflow (mode: test / production, 확인 칸에 고른 이름을 그대로 적음). PR·푸시에서는 시험과 빌드만 합니다.
- **production은 main 브랜치에서만** 돌립니다(다른 브랜치에서 고르면 멈춤). 저장소 Settings › Environments › `rs-api`에서 **Deployment branches를 `main`만**, **Required reviewers**(배포 승인할 선생님)를 꼭 걸어 두세요. 그래야 쓰기 권한이 있는 누구든 아무 브랜치로 운영에 올리는 일을 막습니다.
- 웹 운영 배포(`release.yml`)는 **기본으로** 이 워크플로를 main·production으로 불러 API도 같은 커밋으로 다시 올립니다(위 승인은 그대로 받음). `API 서버(피클·Claude 연결)는 그대로 두기` 칸을 켰을 때만 건너뛰고, 그때는 실행 요약에 경고가 남습니다(웹과 API 버전이 달라지면 관리자 판정·파일 모양이 어긋나므로 되도록 켜지 마세요).
- 서버 버전은 빌드할 때 `package.json` 버전 + 커밋(예: `2.4.0+d10b27e`)으로 박습니다. `GET /`, MCP `initialize`, `/openapi.json`에 나옵니다. 내 컴퓨터 시험에서는 `-dev`.
- **production**: 운영 함수 앱 `daejin-rs-api`에, `deploy/production-version`에 적힌 커밋(웹 운영 배포와 같은 커밋)으로 빌드해 올립니다. 실행 요약에 그 버전과 커밋이 나옵니다. 웹을 운영 배포(되돌리기 포함)한 뒤 API도 이것으로 다시 올립니다.
- **test**: 지금 브랜치를 **테스트 함수 앱에만** 올립니다. 저장소 변수(Settings › Secrets and variables › Actions › Variables)에 아래가 없거나 운영과 같으면 **올리지 않고 멈춥니다**(운영 앱이 테스트 환경으로 바뀌는 일을 막음).
  - `AZURE_FUNCTIONAPP_NAME_TEST`: 테스트 함수 앱 이름(예: `daejin-rs-api-test`, 운영과 달라야 함)
  - `AZURE_API_URL_TEST`: 그 앱의 주소(`https://….azurewebsites.net`)
  - `AZURE_RESOURCE_GROUP_TEST`: (선택) 리소스 그룹. 없으면 운영과 같은 `rs-report-sorter`
  - (선택) 비밀값 `RS_SMOKE_KEY_TEST`: 테스트 앱에서 만든 시험 키. 키는 함수 앱마다 따로라 운영 `RS_SMOKE_KEY`는 쓰지 않음
  - 테스트 함수 앱 만들 때: 운영처럼 Flex 사용량·Linux·Node 없이 사용자 지정 처리기. **저장소 계정은 운영과 따로**(키·로그인 기록이 섞이지 않게), `RS_TOKEN_KEY`는 첫 배포가 새로 만듦. 배포 앱(`daejin-rs-api-deploy`)에 그 앱의 **웹 사이트 기여자** 역할을 주고, 웹 앱 등록에 `{테스트 주소}/setup/callback` 리디렉션을 더합니다.
  - 테스트 함수 앱이 없으면 API 시험은 내 컴퓨터에서 `RS_APP_ENV=test`로 돌립니다(아래 '개발').
배포 단계는 `RS_TOKEN_KEY`가 없으면 새로 만들어 넣고(로그에는 가려짐), `RS_APP_ENV`를 고른 값으로, `TZ`를 `Asia/Seoul`로 맞춘 뒤 올립니다.
`RS_TOKEN_KEY`를 바꾸면 만들어 둔 키가 모두 못 쓰게 됩니다.

### 처음 한 번: GitHub가 함수 앱에 올릴 수 있게(OIDC, 비밀번호 없음)

1. **Entra › 앱 등록 › 새 등록**: 이름 `daejin-rs-api-deploy`(단일 테넌트, 리디렉션 없음). 만든 뒤 **애플리케이션(클라이언트) ID**와 **디렉터리(테넌트) ID**를 적어 둡니다.
2. 그 앱 › **인증서 및 비밀 › 페더레이션 자격 증명 › 자격 증명 추가**: 시나리오 *GitHub Actions에서 Azure 리소스 배포*, 조직 `gpchoi91`, 리포지토리 `report-sorter`, 엔터티 유형 **환경**, 환경 이름 `rs-api`.
3. **함수 앱 daejin-rs-api › 액세스 제어(IAM) › 역할 할당 추가**: 역할 **웹 사이트 기여자**(Website Contributor), 구성원 `daejin-rs-api-deploy`.
4. **GitHub 저장소 › Settings › Secrets and variables › Actions**에 비밀값 세 개: `AZURE_CLIENT_ID`(1의 클라이언트 ID), `AZURE_TENANT_ID`(1의 테넌트 ID), `AZURE_SUBSCRIPTION_ID`(함수 앱 개요의 구독 ID).
   (`rs-api` 환경은 첫 배포 때 저절로 생깁니다. 운영 배포에 승인을 걸려면 Settings › Environments › rs-api › Required reviewers.)

### 함수 앱 앱 설정

| 이름 | 값 |
|---|---|
| `RS_TOKEN_KEY` | 32바이트 base64. 배포가 없을 때만 만들어 넣음 |
| `RS_APP_ENV` | `test` 또는 `production`. 배포가 맞춤(운영 앱은 늘 `production`) |
| `TZ` | `Asia/Seoul`. 배포가 맞춤(서버 코드도 시작할 때 한국 시각으로 바꿈) |
| `RS_PUBLIC_URL` | 밖에서 보이는 API 주소(로그인 리디렉션 주소의 앞부분). 배포가 맞춤 |
| `AzureWebJobsStorage` | 함수 앱을 만들 때 생김(연결 문자열 또는 `__accountName` + 관리 ID). 관리 ID면 함수 앱 ID에 저장소 **Storage Blob 데이터 기여자** 필요 |
| `RS_STORE_CONTAINER` | (선택) 기본 `rs-api` |
| `RS_OP_TIMEOUT_MS` | (선택) 한 요청을 기다리는 시간. 기본 200000(앞단 230초보다 짧게) |
| `RS_DATA_CACHE_PEOPLE` | (선택) 앱 자료(설정·명단·시간표)를 사람별로 들고 있을 최근 선생님 수. 기본 16. 한 분 자료는 10분. 설정 파일(기능 켜기·끄기·특별실·부서 등)과 권한 명단 판(관리자·담당자 명단)은 서버 전체에서 1분마다 다시 보고, 바뀌었으면 모든 분의 자료를 버림(담당자에서 뺀 분도 1분 안에 막힘) |
| `RS_SIGNIN_SCOPES` | (선택) 로그인 때 청할 권한(빈칸으로 구분). 기본은 앱 등록의 `.default`. 아래 '로그인 권한' 참고 |

웹 앱 등록(`b4d31b71…`) 준비:
- **인증 › 플랫폼 추가 › 모바일 및 데스크톱 애플리케이션**에 리디렉션 URI `{API 주소}/setup/callback`을 넣습니다(브라우저 로그인, 인증 코드 + PKCE). 공용 클라이언트라 비밀 값 없이 서버가 코드를 토큰으로 바꿉니다. 웹이나 SPA 플랫폼에 넣으면 안 됩니다(웹은 비밀 값이 필요하고, SPA는 오래 쓰는 로그인이 24시간뿐).
- **공용 클라이언트 흐름 허용 = 예**(공용 클라이언트로 코드를 토큰으로 바꾸는 데 필요). 코드 로그인(장치 코드)은 서버에서 껐으므로, 학교 조건부 액세스로 장치 코드 흐름을 막아도 키 만들기에는 영향이 없습니다.

### 로그인 권한(리프레시 토큰)

키가 들고 있는 Microsoft 리프레시 토큰은 **청한 권한과 상관없이 그 앱 등록에 동의된 모든 권한**으로 새 토큰을 받을 수 있습니다(Microsoft 동작). 그래서 `RS_SIGNIN_SCOPES`로 로그인 때 청하는 권한을 줄여도 실제로 좁혀지지는 않습니다. 정말 좁히려면 API 전용 앱 등록을 따로 만들어 필요한 위임 권한만 주고, 함수 앱 설정 `RS_CLIENT_ID`를 그 앱으로 바꾸세요(기존 키는 다시 만들어야 함).

## 개발

```
npx tsc -p api/tsconfig.json     타입 확인
node api/test/run.mjs            시험
node api/build.mjs               api-dist/ 만들기(서버 한 파일 + host.json + start.sh)
RS_STORE_DIR=/tmp/rs RS_TOKEN_KEY=$(openssl rand -base64 32) RS_APP_ENV=test node api-dist/server.js
```

Flex 사용량의 사용자 지정 처리기 이미지에는 Node가 없어서, 배포 묶음에 Node 실행 파일(`bin/node`)을 함께 넣고 `start.sh`가 `/tmp`로 복사해 실행합니다.

서버는 앱의 `src/webparts/reportSorter/services` 코드를 그대로 씁니다(서비스 모듈 상태 때문에 요청을 한 번에 하나씩 처리).
업로드·시간표 바꾸기·M365 관리 같은, 화면 쪽에 흐름이 있는 기능은 다음 단계에서 서버용으로 옮겨 넣습니다.
