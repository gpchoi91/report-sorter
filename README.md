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
