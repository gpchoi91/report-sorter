# 편의 기능 API (피클 연결)

피클 같은 AI 비서가 편의 기능 앱의 기능을 **선생님 본인 이름으로** 부를 수 있게 하는 HTTPS API입니다.
학교 Azure의 함수 앱(`daejin-rs-api`, Flex 사용량, 사용자 지정 처리기)에서 돕니다.

- 주소: `https://daejin-rs-api-gqgrdha3bvf9gge0.koreacentral-01.azurewebsites.net`
- 피클에게 줄 안내: `<주소>/guide` · 형식: `<주소>/openapi.json` · 키 만들기: `<주소>/setup` · 키 목록 보기·지우기(앱 관리자): `<주소>/keys`

## 키 두 가지

| 키 | 앞머리 | 열리는 것 | 만들 수 있는 사람 |
|---|---|---|---|
| 선생님용 | `rst_` | 선생님이 앱에서 쓰는 기능: 시간표·급식·학사일정, 선생님·학생 찾기, 채팅, 회람·투표, 지도 당번, 특별실, 연수 | 앱 선생님 명단에 있는 분 |
| 관리자용 | `rsa_` | 위에 더해 관리 작업(설정 보기, 사용 기록, 키 목록·지우기 등) | 앱 관리자만 |

- 키는 `/setup`에서 학교 Microsoft 계정으로 로그인해 만듭니다(보통 브라우저 로그인, 다른 기기에서는 코드 로그인). 키 종류는 서버가 정합니다: 일반 선생님은 로그인하면 선생님용 키가 바로 나오고, 앱 관리자 계정만 로그인한 뒤 선생님용·관리자용을 고릅니다(고르기는 10분 안에, 한 번만). 그 계정 **본인으로** 움직이므로 앱에서 안 열린 기능은 API로도 안 열립니다.
- 관리자 작업은 부를 때마다 그 계정이 **지금도** 앱 관리자인지 다시 확인합니다.
- 선생님용 키로는 **학적 변경**, 관리 탭, M365 간편 관리센터, 계정 만들기·바꾸기, 새 학년도 바꾸기, 실행기 작업, 학생 비밀번호 바꾸기를 할 수 없습니다. 학적 변경·M365·관리 기능은 서버가 기능 단위로 막습니다(`TEACHER_KEY_BLOCKED_FEATURES`). 그 선생님이 앱에서 담당자여도 마찬가지입니다.
- 서버는 키 원문을 저장하지 않습니다(SHA-256 해시만). Microsoft 로그인(리프레시 토큰)은 `RS_TOKEN_KEY`로 AES-256-GCM 암호화해 함수 앱 저장소(Blob `rs-api` 컨테이너)에 둡니다.
- 키 목록 화면 `/keys`: 앱 관리자 계정으로 학교 로그인하면 키 목록(선생님, 종류, 이름표, 만든 때, 마지막 사용)을 보고 확인 창을 거쳐 지울 수 있습니다. 키를 새로 만들지 않고, 로그인은 30분(화면 메모리에만, 새로 고치면 다시 로그인). 볼 때·지울 때마다 서버가 지금도 앱 관리자인지 다시 확인합니다. Microsoft 쪽은 `/setup/callback`을 그대로 써서 Entra 설정을 바꿀 필요가 없습니다. 마지막 사용은 키로 부를 때 한 시간에 한 번 `keys-used/`에 적습니다.
- 키가 새어 나간 것 같으면: `/keys` 화면, 관리자용 키로 `admin-keys` → `admin-key-revoke`, 또는 그 키로 `DELETE /v1/key`. Microsoft 계정 비밀번호를 바꾸거나 로그인 세션을 끊어도 키가 멈춥니다.

## 앱에 새 기능이 생기면

API에 **저절로 들어가지 않습니다.** 앱의 흐름 상당 부분이 화면 코드에 있어서, 새 기능은 `api/src/ops.ts`에 작업으로 따로 만들어야 합니다.

1. `api/src/ops.ts`의 `OPS`에 작업 추가: 이름, 설명, 앱 기능 키(`feature`), 받는 값(`params`), 바꾸거나 보내면 `write: true`. 앱 `services`의 함수를 그대로 부르고, 화면 전용 코드(File, canvas, saveBlob)는 서버용으로 옮긴다.
2. **기본은 관리자용 키 전용.** 선생님께 열어도 된다고 정했을 때만 `TEACHER_KEY_OPS`에 이름을 넣는다. 학적 변경·M365·관리 기능은 넣어도 서버가 막는다(`TEACHER_KEY_BLOCKED_FEATURES`).
3. `api/test/api.test.ts`에 권한 시험 추가 → `node api/test/run.mjs`.
4. PR → 내 컴퓨터에서 `RS_APP_ENV=test`로 돌려 확인(아래 '개발') → 웹 운영 배포 뒤 Actions에서 production으로 배포(선생님 확인 뒤).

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

작업 목록과 받는 값은 `/guide`에 늘 최신으로 나옵니다.

## Claude 커넥터로 연결 (MCP)

Claude(claude.ai·데스크톱·모바일 앱)에서 키를 붙여 넣지 않고 **학교 계정 로그인만으로** 이 API를 쓰는 길입니다.

- 주소: `<주소>/mcp` (Streamable HTTP, JSON-RPC). Claude 설정 › 커넥터 › **사용자 지정 커넥터 추가**에 이 주소만 넣으면 됩니다.
- 로그인: Claude가 OAuth(인증 코드 + PKCE S256, 동적 클라이언트 등록)로 연결합니다. 학교 Microsoft 로그인 → 동의 화면(`연결하기`) → Claude로 돌아감. Microsoft 쪽은 `/setup/callback`을 그대로 쓰므로 **Entra 설정을 바꿀 필요가 없습니다.**
- 권한: 키와 같습니다. 일반 선생님은 선생님용, 앱 관리자는 동의 화면에서 선생님용·관리자용을 고릅니다. 연결하면 그 계정 이름으로 `커넥터` 라벨이 붙은 키가 하나 생기고, Claude가 그 키를 토큰으로 씁니다. 끊으려면 `admin-key-revoke`나 그 토큰으로 `DELETE /v1/key`.
- 도구: 그 키로 쓸 수 있는 작업(`/v1/ops`와 같음)이 그대로 MCP 도구가 됩니다. 바꾸거나 보내는 작업(`write: true`)은 도구 설명에 "부르기 전에 사용자 확인"을 달고 `destructiveHint`로 표시합니다.
- 돌아갈 주소는 `https://claude.ai/api/mcp/auth_callback`, `https://claude.com/api/mcp/auth_callback`만 받습니다. 더 열려면 함수 앱 설정 `RS_MCP_REDIRECTS`(https, 쉼표로 구분).
- 안내 주소: `/.well-known/oauth-protected-resource`, `/.well-known/oauth-authorization-server`. 키 없이 `/mcp`를 부르면 401과 `WWW-Authenticate: Bearer resource_metadata=...`.
- 코드는 5분, 한 번만 쓸 수 있습니다. 등록한 클라이언트는 Blob `oauth-clients/`, 코드는 `oauth-codes/`에 둡니다(키 원문은 암호화).

## 테스트와 운영

함수 앱 설정 `RS_APP_ENV`가 `test`면 웹 테스트 주소와 같이 `(테스트)` 폴더·목록만 쓰고 채팅은 나에게만 갑니다(`testGuard`). `production`이면 운영과 같습니다. 배포할 때 고릅니다.

## 배포

Actions › **API 서버(피클 연결)** › Run workflow (mode: test / production, 확인 칸에 고른 이름을 그대로 적음). PR·푸시에서는 시험과 빌드만 합니다.
- **production**: `deploy/production-version`에 적힌 커밋(웹 운영 배포와 같은 커밋)으로 빌드해 올립니다. 실행 요약에 그 버전과 커밋이 나옵니다. 웹을 운영 배포(되돌리기 포함)한 뒤 API도 이것으로 다시 올립니다.
- **test**: 지금 브랜치로 올립니다. 함수 앱이 하나뿐이라 **운영 앱의 API도 테스트 환경으로 바뀝니다.** 그래서 학교에서 쓰는 동안에는 쓰지 말고, API 시험은 내 컴퓨터에서 `RS_APP_ENV=test`로 돌립니다(아래 '개발'). 부득이 썼다면 끝나고 production으로 다시 올립니다.
배포 단계는 `RS_TOKEN_KEY`가 없으면 새로 만들어 넣고(로그에는 가려짐), `RS_APP_ENV`를 고른 값으로 맞춘 뒤 올립니다.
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
| `RS_APP_ENV` | `test` 또는 `production`. 배포가 맞춤 |
| `RS_PUBLIC_URL` | 밖에서 보이는 API 주소(로그인 리디렉션 주소의 앞부분). 배포가 맞춤 |
| `AzureWebJobsStorage` | 함수 앱을 만들 때 생김(연결 문자열 또는 `__accountName` + 관리 ID). 관리 ID면 함수 앱 ID에 저장소 **Storage Blob 데이터 기여자** 필요 |
| `RS_STORE_CONTAINER` | (선택) 기본 `rs-api` |

웹 앱 등록(`b4d31b71…`) 준비:
- **인증 › 플랫폼 추가 › 모바일 및 데스크톱 애플리케이션**에 리디렉션 URI `{API 주소}/setup/callback`을 넣습니다(브라우저 로그인, 인증 코드 + PKCE). 공용 클라이언트라 비밀 값 없이 서버가 코드를 토큰으로 바꿉니다. 웹이나 SPA 플랫폼에 넣으면 안 됩니다(웹은 비밀 값이 필요하고, SPA는 오래 쓰는 로그인이 24시간뿐).
- **공용 클라이언트 흐름 허용 = 예**. 코드 로그인(장치 코드)에도 필요합니다. 학교 조건부 액세스가 장치 코드 흐름을 막으면 코드 로그인은 AADSTS53003으로 막히므로 브라우저 로그인을 쓰세요.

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
