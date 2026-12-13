# report-sorter 작업 메모

## 편의 기능 API(피클 연결, `api/`)

앱에 새 기능을 넣거나 기능의 권한·흐름을 바꾸면 API에는 저절로 들어가지 않는다. 바꾼 뒤 `api/README.md`의 "앱에 새 기능이 생기면"을 따른다.

- 새 작업은 기본으로 **관리자용 키 전용**. 선생님용 키는 `api/src/ops.ts`의 `TEACHER_KEY_OPS` 허용 목록에 넣은 것만 열린다(선생님 확인 뒤에만 추가).
- 학적 변경(`enrollment`)·M365·관리 기능은 선생님용 키로 열지 않는다(`TEACHER_KEY_BLOCKED_FEATURES`).
- 서비스 함수의 이름·인자를 바꾸면 `npx tsc -p api/tsconfig.json`과 `node api/test/run.mjs`로 API가 깨지지 않았는지 확인한다.
- 저장소가 공개라 Actions 기록도 공개: 배포 확인 단계에서 이름·명단 같은 결과 내용을 찍지 않는다.
