# 우리 반 비공개 경매

학급 화폐로 하는 비공개(밀봉) 경매 웹앱입니다. 화면은 GitHub Pages, 데이터는 구글 시트(Apps Script)에 있습니다.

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
