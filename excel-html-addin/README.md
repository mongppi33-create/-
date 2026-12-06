# HTML 시트 — Excel 콘텐츠 추가 기능 (시제품)

Excel 시트 위에 HTML 페이지를 띄우고 셀과 실시간으로 연결합니다. ppt-html 스킬(PPHTML-BD)의 "슬라이드 위 HTML"을 Excel 로 옮긴 것으로, VBA 대신 **Office 추가 기능(Office.js)** 을 써서 Windows·Mac·웹 Excel 에서 같은 파일이 동작하도록 설계했습니다.

![미리보기](docs/preview.png)

## 무엇을 하나

- 시트에 놓인 추가 기능 영역 안에 원하는 HTML 페이지(차트, 대시보드, 입력 양식, 애니메이션)를 보여 줍니다.
- 페이지는 `xl.read` · `xl.write` · `xl.watch` · `xl.select` 로 셀을 읽고 씁니다. 셀이 바뀌거나 재계산되면 `watch` 한 범위가 페이지로 다시 전달됩니다.
- 페이지 HTML 은 **통합 문서 안**(추가 기능 설정)에 저장됩니다. 파일을 보내면 페이지도 함께 갑니다. 서버에 올리는 것은 공통 실행부(runtime) 하나뿐입니다.

## 페이지에서 쓰는 API

실행부가 페이지에 자동으로 넣어 주므로 따로 포함할 것이 없습니다.

```js
const info = await xl.ready;                     // { host, platform, mock }
const values = await xl.read("Sheet1!A1:C7");    // 2차원 배열
await xl.write("Sheet1!C2:C7", [[1],[2],[3],[4],[5],[6]]); // 범위 크기와 같아야 함
const stop = xl.watch("A1:C7", v => render(v));  // 지금 한 번 + 바뀔 때마다
await xl.select("Sheet1!B4");                    // Excel 선택 이동
window.addEventListener("xlhide", pause);        // 영역이 안 보일 때 루프 멈춤
window.addEventListener("xlshow", resume);
```

주소는 `A1`, `B2:C7`, `Sheet1!A1`, `'시트 이름'!$A$1:$B$2`, 이름 정의(`Sales_2026`)를 받습니다. 한 번에 최대 20,000칸, 동시 요청 64개, 감시 범위 32개로 제한합니다.

## 빠르게 해 보기

```bash
cd excel-html-addin
npm install
npm run preview        # http://localhost:3000/runtime.html?mock=1&sample=kpi
```

브라우저 미리보기에서는 아래쪽에 가상 시트가 나타나며, 셀을 고치면 페이지가 바로 바뀝니다.

## Excel 에 올리기 (개발용 사이드로드)

먼저 공통 단계로 인증서를 설치하고 서버를 켭니다.

```bash
npm run certs          # localhost HTTPS 인증서 설치 (처음 한 번)
npm start              # https://localhost:3000
```

| 환경 | 방법 |
|---|---|
| Windows Excel | `npm run sideload` (Excel 이 열리며 추가 기능이 등록됨). 이후 **삽입 → 추가 기능 → 내 추가 기능 → HTML 시트** |
| Mac Excel | `manifest.xml` 을 `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` 에 복사한 뒤 Excel 재시작 → **삽입 → 추가 기능 → 내 추가 기능** |
| Excel 웹 | **삽입 → 추가 기능 → 내 추가 기능 관리 → 내 추가 기능 업로드** 에서 `manifest.xml` 선택 |

영역이 생기면 예시(월별 실적 대시보드, 시작용 빈 페이지)를 고르거나 내 HTML 을 붙여 넣습니다. 오른쪽 위 `⋯` 메뉴에서 페이지를 바꾸거나 고칠 수 있습니다.

## 내 페이지 만들기

- 한 파일짜리 HTML 이면 그대로 붙여 넣으면 됩니다.
- CSS·JS 를 따로 둔 경우 `npm run pack -- 내페이지.html` 로 한 파일(`내페이지.packed.html`)로 합칩니다. `https:` 로 연결한 라이브러리는 그대로 둡니다.
- ppt-html 디자인 키트(`vendor/ppt-html/kit.css`, 테마)를 링크해 쓸 수 있습니다. 예시 `samples-src/kpi.html` 참고.
- 셀 값을 `innerHTML` 로 넣을 때는 이스케이프합니다(예시의 `esc()`).

## 실제 배포

1. `public/` 폴더를 HTTPS 정적 호스팅(GitHub Pages, Azure Static Web Apps, 사내 웹 서버 등)에 올립니다.
2. `node scripts/set-base-url.mjs https://호스트/경로` → `manifest.prod.xml` 생성.
3. 조직 배포는 Microsoft 365 관리 센터의 **통합 앱**에 `manifest.prod.xml` 을 올리면 사용자 Excel 에 자동으로 나타납니다.

## 구조

```
manifest.xml          콘텐츠 추가 기능 매니페스트 (Workbook, ExcelApi 1.9)
public/
  runtime.html/js/css 실행부: 어댑터 선택, 페이지 표시, 메뉴, 미리보기 시트
  bridge.js           페이지 요청 검사·처리, 감시 범위 갱신 (DOM 무관, 단위 테스트 대상)
  protocol.js         메시지 형식, 주소·값 검증
  page-doc.js         페이지에 API 주입, 저장 전 검사
  excel-adapter.js    Office.js 로 통합 문서 접근
  mock-adapter.js     메모리 통합 문서 (미리보기·테스트)
  sdk/xlhtml.js       페이지 쪽 `xl` API
  samples/            묶인 예시 (npm run build 로 생성)
samples-src/          예시 원본
scripts/              pack, build-samples, serve, set-base-url
tests/unit, tests/e2e Node 테스트, Playwright 브라우저 테스트
vendor/ppt-html/      ppt-html 디자인 키트 CSS (MIT)
```

## 동작 원리와 보안

- 페이지는 `sandbox="allow-scripts allow-forms allow-modals"` iframe(`srcdoc`)에서 돕니다. 출처가 분리되어 있어 실행부의 DOM 이나 Office.js 에 직접 닿지 못하고, `postMessage` 로만 요청합니다.
- 실행부는 자기가 만든 iframe 에서 온 메시지만 받고, 작업 종류·주소 형식·범위 크기·값 형태를 검사한 뒤에만 Excel 에 전달합니다.
- 페이지가 외부 사이트에 요청을 보내는 것은 막지 않습니다(일반 웹 페이지와 같음). 출처를 모르는 HTML 은 붙여 넣지 마십시오.

## ppt-html (Windows VBA 방식) 과의 차이

| | ppt-html (.pptm) | HTML 시트 (추가 기능) |
|---|---|---|
| 실행 장치 | VBA + WebView2 를 슬라이드 쇼 창에 붙임 | Office 콘텐츠 추가 기능 |
| Windows / Mac / 웹 | 동작 / 대화형 콘텐츠로 일부 / 그림 | 셋 다 같은 코드 (ExcelApi 1.9 이상) |
| 매크로 허용 | 필요 | 불필요 |
| 필요한 것 | 없음 (파일만) | 실행부 호스팅 + 추가 기능 등록 |
| 데이터 연결 | 없음 | 셀 읽기·쓰기·변경 감시 |

## 확인한 범위

- 단위 테스트 32건 (프로토콜·중계·주입·묶기, 가짜 Office 객체로 Excel 어댑터 경로), 줄 커버리지 약 95% (`public/*.js` 중 runtime.js 제외).
- Playwright 브라우저 테스트 7건: 예시 렌더링, 셀 변경 → 페이지 갱신, 페이지 → 셀 쓰기, 선택 이동, 빈 시트 처리, 붙여 넣기·저장·새로고침 유지, 샌드박스 격리, 잘못된 입력 거부.
- **실제 Excel(Windows·Mac·웹)에서는 아직 실행해 보지 않았습니다.** 매니페스트 검증(`npm run validate`)도 Microsoft 검증 서비스에 접속할 수 없는 환경이라 돌리지 못했고, XML 형식만 확인했습니다. 첫 사이드로드 때 `npm run validate` 를 먼저 돌리십시오.
- 통합 문서 설정에 넣을 수 있는 페이지 크기 한도는 실측하지 않았습니다. 1.5 MB 를 넘으면 경고만 냅니다.

## 라이선스

이 폴더의 코드는 MIT. `vendor/ppt-html/` 은 PPHTML-BD (MIT, Copyright (c) 2026 Krocean and PPHTML-BD contributors) 의 디자인 키트이며 원 라이선스는 `vendor/ppt-html/LICENSE` 에 있습니다.
