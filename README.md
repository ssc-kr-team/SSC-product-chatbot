# Product Chatbot 운영형 패키지

이 패키지는 외부 링크 배포용 운영 버전입니다.

포인트
- 일반 사용자는 `/app/` 링크로 접속해 질문
- 관리자만 토큰으로 엑셀 업로드
- 업로드 즉시 중앙 데이터 반영
- 모든 사용자가 같은 최신 데이터 사용

## 실행
```bash
pip install -r requirements.txt
set ADMIN_TOKEN=your-secret-token
python app.py
```

접속:
```text
http://localhost:8000/app/
```

## 관리자 사용
왼쪽의
- 관리자 토큰 입력
- 새 엑셀 선택
- 업로드 및 반영

## 배포
Render 기준:
1. GitHub에 업로드
2. New Web Service
3. 환경변수 `ADMIN_TOKEN` 설정
4. 배포
5. `https://your-app.onrender.com/app/` 접속

## 데이터 파일
- `data/product_master.xlsx`
- 시트명 기본 `MASTER_DB`
