# 우리 반 비공개 경매

학급 화폐로 하는 비공개(밀봉) 경매 웹앱입니다. 화면은 GitHub Pages, 데이터는 구글 시트(Apps Script)에 있습니다.

## 바로가기

| 화면 | 주소 | 어디서 여나요 |
| --- | --- | --- |
| 👩‍🏫 **선생님 화면** | https://wtoong.github.io/class-auction/?page=teacher | 선생님 PC·태블릿 (비밀번호 필요) |
| 📺 **전광판** | https://wtoong.github.io/class-auction/?page=board | 교실 TV |
| 📱 **학생 화면** | https://wtoong.github.io/class-auction/ | 아이들 태블릿 (번호와 PIN 필요, 전광판 QR로도 접속) |

| 관리할 때 | 주소 |
| --- | --- |
| 구글 시트 (학생·상품·설정) | https://sheets.google.com 에서 경매 시트 열기 |
| Apps Script (코드 붙여 넣기·배포) | 경매 시트 → 확장 프로그램 → Apps Script |
| Code.gs 복사 | https://github.com/wtoong/class-auction/blob/main/apps-script/Code.gs |
| 상품 사진 폴더 | https://github.com/wtoong/class-auction/tree/main/images |

- 상품 추가·수정·사진·비활성화: 선생님 화면의 [🎁 상품]
- 선생님 비밀번호: 시트 [설정] 탭
- 학생 PIN: 시트 [학생] 탭 C열, 또는 선생님 화면의 [🔑 PIN 카드]

## 파일

| 파일 | 어디에 쓰나요 |
| --- | --- |
| `index.html` | GitHub Pages 화면 (학생 · 선생님 `?page=teacher` · 전광판 `?page=board`) |
| `apps-script/Code.gs` | 구글 시트 → 확장 프로그램 → Apps Script 의 `Code.gs` |
| `images/` | 상품 사진. 시트 [상품] 탭 '사진' 칸에 파일 이름을 적으면 보여요 |
| `apps-script/Index.html` | Apps Script 의 `Index` 파일 (Apps Script 주소로 직접 열 때 사용) |

## 설정
1. Apps Script 를 웹 앱으로 배포합니다 (실행: 나, 액세스: 모든 사용자).
2. `index.html` 맨 위 `window.AUCTION_API_URL` 에 웹 앱 주소(`…/exec`)를 넣습니다.
3. Settings → Pages → Deploy from a branch → `main` / `(root)`.

## 경매 규칙
- 상품 1개: 1등 낙찰, 값은 2등 금액 (혼자면 최소 가격). 1등 동점이면 동점자만 한 번 재입찰, 또 같으면 가위바위보.
- 같은 상품 N개: 상위 N명 낙찰, 모두 (N+1)등 금액 (입찰자가 N명 이하면 최소 가격). 경계 동점은 바로 가위바위보.
- 입찰은 최소 가격 이상 · 잔액 이하 · 상품마다 1번. 공개는 낙찰자와 낙찰가만.
