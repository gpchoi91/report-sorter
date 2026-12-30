# 구름 송아지 글꼴(2.4.40)

바깥 주소(CDN)에서 받지 않고 앱에 함께 담는다. 쓰는 곳은 `web/fonts.css`.

| 파일 | 무엇 | 저작권 |
| --- | --- | --- |
| `NanumSquareRoundR/B/EB.woff2` | 나눔스퀘어라운드(네이버). 고치지 않은 원본(npm `@kfonts/nanum-square-round` 0.2.0) | SIL OFL 1.1, `NanumSquareRound-OFL.txt` |
| `CloudEmoji.woff2` | 앱에 쓰는 이모지만 고른 색 그림 글꼴. 그림은 Fluent Emoji(마이크로소프트) | MIT, `CloudEmoji-MIT.txt` |

## CloudEmoji.woff2 다시 만들기

앱에 없던 이모지를 새로 쓰면 그 글자만 기기 이모지로 나온다(고장은 아님). 맞추고 싶을 때만 다시 만든다.

1. `src`와 `web`의 `.ts`, `.tsx`에서 쓰는 이모지를 모은다. 글자처럼 쓰는 것(✖ ✔ ☑ ↔ ↕ ↗ ▶ ◀ 등)은 뺀다. 글자색을 따라야 해서다.
2. npm `@iconify-json/fluent-emoji`에서 그 이모지의 SVG를 `emoji_u<유니코드>.svg` 이름으로 꺼낸다. 👤, 👥는 옅은 파랑으로 칠했다.
3. nanoemoji로 글꼴을 만든다. 설정(toml)은 `family = "Cloud Emoji"`, `color_format = "cbdt"`, `bitmap_resolutions = [96]`.
4. fontTools로 cmap에서 U+2000보다 작은 글자를 지운다(남기면 빈칸과 숫자 폭이 넓어진다). 그다음 woff2로 저장한다.

색 그림 글꼴(CBDT)을 모르는 브라우저(아이폰, 아이패드의 사파리)는 `tech(color-CBDT)` 때문에 이 글꼴을 건너뛰고 그 기기의 이모지를 쓴다.

송아지와 구름은 새로 그린 그림이다. 처음 화면 것은 `src/webparts/reportSorter/components/CloudCalf.tsx`, 빈 화면 것은 `ReportSorter.module.scss`의 `--rs-calf`.
