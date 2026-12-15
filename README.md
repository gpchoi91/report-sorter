# 학생 보고서 분류 Teams 앱

활동 담당 교사가 올린 학생 보고서(hwp, hwpx, xlsx, zip)를 학번·이름으로 반별 분류해
SharePoint `문서/17. 학생보고서/{학년도}/{학년반(담임)}/{활동명}/`에 저장하고,
학년반 폴더의 참여기록 엑셀에 기록하며, 담임 교사에게 Teams 1:1 채팅으로 알립니다.

## 두 가지 배포 방식

| | SPFx (정식) | 웹 버전 (테스트) |
|---|---|---|
| 코드 | `src/` | `web/` + `src/`의 화면·서비스 재사용 |
| 빌드 | `npm run build` → `sharepoint/solution/report-sorter.sppkg` | `npm run web:build` → `web-dist/` (GitHub Pages 자동 배포) |
| 로그인 | SharePoint 위임 권한 (API 액세스 승인) | Entra 앱 등록 + MSAL (Teams 안에서는 NAA) |

웹 버전의 Entra 앱 ID는 `web/public/app-config.json`에 넣습니다.

## 테스트
`npm run build` 가 Jest 단위 테스트(`classify.test.ts`)를 함께 실행합니다.

## 운영 / 테스트 환경 (1.58.0~)

| | 주소 | 무엇이 올라가나 | Teams 앱 |
|---|---|---|---|
| 테스트 | https://gpchoi91.github.io/report-sorter/staging/ | `main`의 최신 코드(올리면 몇 분 안에 바뀜) | 「대진고 편의 기능(테스트)」 관리자만 |
| 운영 | https://gpchoi91.github.io/report-sorter/ | `deploy/production-version`에 적힌 버전(커밋) | 「대진고 편의 기능」 전체 선생님 |

- 테스트 주소는 `VITE_APP_ENV=test`로 빌드되어 화면 위에 노란 🧪 띠가 보이고,
  `services/testGuard.ts`가 모든 쓰기 호출을 거릅니다.
  - 채팅·채널 메시지 → 받는 사람 대신 **나와의 채팅**(이름에 `(테스트)`가 붙은 채널은 그대로)
  - Outlook 모임 → 초대 없이 내 일정에만
  - 파일·폴더·엑셀 → 폴더 이름이 `(테스트)`로 끝나는 폴더 안과 내 OneDrive만(파일 이름에만 붙은 `(테스트)`는 인정하지 않음). 옮기기·복사는 도착 폴더도 그런 폴더여야 함. 운영 파일은 읽기만
    - 테스트용 링크 파일(학적변동·명단 등)은 `(테스트)`로 끝나는 폴더로 옮겨 두어야 저장됩니다
  - SharePoint 목록 → 이름에 `(테스트)`가 있는 목록만
  - 보고서 폴더 `17. 학생보고서(테스트)`, 설정 폴더 `00. 앱 설정(테스트)`(처음 열 때 운영 설정을 한 번 복사), 예약 알림 목록 `예약 알림(테스트)`
- **운영 배포**: GitHub › Actions › `운영 배포 / 되돌리기` › Run workflow(버전 칸 비움) → 지금 main을 운영에 올림(기록: `deploy/production-history`).
- **되돌리기**: 같은 워크플로에 예전 버전(예: `v1.57.1`)을 넣어 실행. SharePoint 앱도 그 버전의 sppkg를 앱 카탈로그에 다시 올리고 배포합니다.

### 운영 배포 순서
1. **버전 숫자 맞추기**: 아래 세 곳을 같은 버전으로 고쳐 `main`에 올리고 테스트 주소에서 확인합니다.
   - `package.json`의 `version` (예: `2.4.1`)
   - `config/package-solution.json`의 `solution.version`과 `features` 안 `version` (네 자리, 예: `2.4.1.0`)
   - `src/webparts/reportSorter/services/version.ts`의 `APP_VERSION` (예: `2.4.1`)
2. **웹·API 올리기**: GitHub › Actions › `운영 배포 / 되돌리기` › Run workflow(버전 칸 비움). API 서버도 같은 커밋으로 함께 올라갑니다.
3. **SharePoint 앱 올리기**: 같은 날, 같은 커밋에서 `npm run build`로 만든 **같은 버전 sppkg**(`sharepoint/solution/report-sorter.sppkg`)를
   사이트 앱 카탈로그의 **‘SharePoint용 앱’**에 올리고(같은 이름 `report-sorter.sppkg`를 바꿔 올림) **배포**를 누릅니다.
4. **확인**: 운영 배포 실행 요약(Actions › 그 실행 › Summary)에 나온 sppkg 버전과 앱 카탈로그의 report-sorter 앱 버전 칸이 같은지 봅니다.
   3을 빠뜨리면 Teams 탭·SharePoint 페이지(sppkg로 올린 웹 파트)는 옛 버전으로 남습니다.
- 테스트용 Teams 앱 매니페스트: `teams/test-app/manifest.json`

## 「선생님께 채팅」 전용 Teams 앱 (1.85.0~)
- 같은 웹 주소에 `?app=chat`을 붙이면 '선생님께 채팅 보내기' 화면만 엽니다(처음 화면·다른 기능 없음, `services/singleApp.ts`).
- 매니페스트: 운영 `teams/chat-app/`(…/report-sorter/?app=chat), 테스트 `teams/chat-test-app/`(…/staging/?app=chat).
  폴더 안 `manifest.json`·`color.png`·`outline.png` 세 파일만 폴더 없이 zip으로 묶어 Teams 관리 센터에 올립니다(아이콘 원본 svg는 `teams/icon-src/`).
- 순서: 운영 배포로 운영이 1.85.0 이상이 된 **뒤에** 운영 zip을 올립니다(옛 버전은 `?app=chat`을 몰라 편의 기능 전체가 뜸).
- 운영 배포(release.yml)를 하면 편의 기능 앱과 함께 바뀝니다. 이름·아이콘을 바꿀 때만 `version`을 올려 다시 올립니다.
- 이 앱에서 보낸 투표·회람 바로가기는 이 앱을 엽니다(앱이 모두에게 깔린 뒤에 쓰기). 아침 '오늘 한눈에' 채팅 맞추기는 편의 기능 앱에서만 합니다.

## 새 학년도 체크리스트·관리자 인수인계 문서 (1.77.0~)
- 관리 › 새 학년도 체크리스트 화면과 '인수인계 문서 받기(Word)'는 `services/yearChecklist.ts`의 `YEAR_STEPS` 한 곳에서 만들어집니다.
- **관리자가 다음 관리자에게 알려야 하는 기능(새 학년도에 할 일, 새 권한, 새 관리 탭·갈래)을 더하거나 바꾸면 `YEAR_STEPS`(권한이면 `EXTRA_SCOPES`)도 함께 고칩니다.**
  `services/yearChecklist.test.ts`가 관리 탭·새 학년도 갈래·다른 기능의 관리자 전용 탭·코드의 Graph 권한이 목록에 빠지면 실패합니다.
