# AI 윤리 딜레마 토론 활동지

## GitHub Pages (학생용 미리보기)
Settings → Pages → Deploy from a branch → main / (root) → Save.
예상 주소: https://godliness1909-sys.github.io/high_s/

카드 선택, 역할 안내(비판적 질문자), 타이머, 결과 작성·복사·인쇄 기능을 사용할 수 있습니다. GitHub Pages는 정적 호스팅이므로 실제 제출과 관리자 조회는 작동하지 않습니다.

## 실제 제출 및 관리자 기능 (Google Apps Script)
1. https://script.google.com/ 에서 새 프로젝트를 만듭니다.
2. apps-script/Code.gs 내용을 기본 Code.gs에 붙여넣습니다.
3. HTML 파일을 추가하고 이름을 Index로 지정하여 저장소의 index.html 내용을 붙여넣습니다.
4. setup 함수를 한 번만 실행하고 권한을 승인합니다. 실행 로그의 관리자 비밀번호와 시트 주소를 안전하게 보관합니다. setup을 다시 실행하면 새 시트와 비밀번호가 생깁니다.
5. 배포 → 새 배포 → 웹 앱 → 실행 사용자: 나 → 액세스 권한: 모든 사용자(학교 계정 정책에 따라 제한 가능).
6. 생성된 /exec 주소를 학생에게 제공합니다. 시크릿 창에서 제출, 관리자 인증 및 CSV 다운로드를 시험합니다.
7. 학생 개인정보는 입력하지 않도록 지도하고, 시트와 관리자 비밀번호는 공유하지 않습니다. 수업 종료 후 공개 배포를 제한합니다.

실제 학생 데이터는 GitHub에 저장하지 않습니다. Google 계정 연동과 실제 배포 테스트는 별도로 필요합니다.
