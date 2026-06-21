# Tistory Automation

Excel과 HTML 파일을 읽어 티스토리 글을 작성하고 예약 발행하는 Windows용 자동화 프로그램입니다.

## 주요 기능

- T/t로 시작하는 Excel 시트 처리
- HTML 본문 및 이미지 업로드
- 대표 이미지 설정
- 티스토리 태그 입력
- 홈주제 선택
- 예약 발행
- 기존 글 `rep` 수정
- Excel 원자적 저장 및 자동 백업
- 캡챠와 보안 인증 시 수동 입력 대기

## 설치

```powershell
pip install -r requirements.txt
playwright install chromium
```

## 실행

```powershell
python tstory_f.py
```

기본 경로는 현재 사용자 환경에 맞춰 코드 상단에 설정되어 있습니다. 다른 PC에서 사용할 때는 `EXCEL_FILE`, `BACKUP_DIR`, `CHROME_PROFILE_DIR`, `THUMB_DIR` 값을 수정해야 합니다.

## 로그인

기존 Chrome 프로필을 사용합니다. 카카오 로그인 또는 캡챠가 나타나면 열린 Chrome 창에서 직접 완료합니다.

환경변수 자동 로그인을 사용할 경우 `.env.example`을 참고하세요. 실제 계정 정보가 포함된 `.env` 파일은 Git에 포함되지 않습니다.

## 주의

- 실행 전 Excel 파일을 닫아 주세요.
- 발행 횟수를 과도하게 설정하면 캡챠가 자주 나타날 수 있습니다.
- 게시 전 테스트용 블로그에서 먼저 확인하는 것을 권장합니다.
- Excel, 로그, 디버그 파일, 이미지, Chrome 프로필은 저장소에서 제외됩니다.
