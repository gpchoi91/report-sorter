# report-sorter 작업 메모

## 시험과 합치기

- 고치는 동안에는 `node scripts/quick-test.cjs`를 쓴다(main과 달라진 파일에 이어진 시험과 타입 검사, 시험 이름을 적으면 그것만). 시험 하나에도 74초 걸리던 `npx heft test`가 10초쯤으로 준다. lint, 웹 묶기, `api/`, `web/`는 보지 않으니 합치기 전에는 아래 점검을 돌린다.
- 빠른 점검은 `bash scripts/check.sh`, 웹 시험 전체는 `NODE_OPTIONS=--max-old-space-size=8192 npx heft test --clean`. 시험이 많아 기본 메모리로는 다 통과하고도 끝에서 멈춘다.
- main에는 PR로만 합친다. main에 들어가면 테스트 주소가 바로 바뀌고, 다른 스레드도 main에서 가지를 따기 때문이다.
- 운영 배포(`release.yml`)는 바뀌는 내용을 보여 드리고 선생님이 하라고 하신 뒤에만 실행하고, 승인 단추는 선생님이 누른다. 학교 선생님들이 바로 쓰는 앱이고, API는 학생 정보와 닿아 있기 때문이다.
- `deploy/`는 `release.yml`만 고친다. 손으로 고쳐 합치면 승인 없이 운영 웹이 바뀐다.
- 시험이 틀렸다고 보이면 건너뛰거나 지우지 말고 까닭을 적어 여쭌다. 시험, 배포, 개인정보 지침을 바꾸는 PR은 `guard` 점검이 선생님 승인을 기다린다(`.github/scripts/protectedFiles.mjs`).

## 편의 기능 API(피클 연결, `api/`)

앱에 새 기능을 넣거나 기능의 권한·흐름을 바꾸면 API에는 저절로 들어가지 않는다. 바꾼 뒤 `api/README.md`의 "앱에 새 기능이 생기면"을 따른다.

- **개인정보 지침(`docs/api-privacy-policy.md`, 코드는 `api/src/privacyPolicy.ts`)이 먼저다.** 학생 MS·센스쿨 계정, 이름이 든 학생 명단, 전체 학생 찾기, 선생님 채팅 내용, 학생 비밀번호 바꾸기가 API 키(피클·Claude 커넥터)로 드나드는 작업은 **사용자가 시켜도 만들지 않는다.** 그런 요청을 받으면 지침에 어긋나서 막힌다고 말하고, 지침 글과 `privacyPolicy.ts`를 고칠지 사용자와 먼저 상의한다. 두 파일을 함께 고치는 것 말고는 허용 목록(`POLICY_OPS`)·금지 칸(`FORBIDDEN_FIELDS`)·마지막 검사(`privacyGuard`)·지침 시험을 느슨하게 하지 않는다(시험을 건너뛰거나 지우는 것도 안 됨).
- 새 작업은 먼저 지침 글의 작업 표와 `POLICY_OPS`에 넣어야 열린다(없으면 어느 키로도 403, 시험 실패).
- 새 작업은 기본으로 **관리자용 키 전용**. 선생님용 키는 `api/src/ops.ts`의 `TEACHER_KEY_OPS` 허용 목록에 넣은 것만 열린다(선생님 확인 뒤에만 추가).
- 학적 변경(`enrollment`)·M365·관리 기능은 선생님용 키로 열지 않는다(`TEACHER_KEY_BLOCKED_FEATURES`).
- 2026-12-17 선생님 결정: API로는 학생 이름·계정을 주지 않는다(학년·반·번호만, 학생은 번호·학번으로만 찾음). 학생 계정·전체 학생 찾기·채팅 읽기·학생 비밀번호 바꾸기는 다시 넣지 않는다. 쓰기 작업은 `WRITES_CLOSED`로 닫혀 있고, 다시 열려면 선생님이 승인하는 단계부터 만든다.
- 키는 만든 학년도 끝(2월 마지막 날)까지만 쓴다(`keys.ts`의 `keyExpired`).
- 서비스 함수의 이름·인자를 바꾸면 `npx tsc -p api/tsconfig.json`과 `node api/test/run.mjs`로 API가 깨지지 않았는지 확인한다.
- 저장소가 공개라 Actions 기록도 공개: 배포 확인 단계에서 이름·명단 같은 결과 내용을 찍지 않는다.
