# Excel Share (Node.js + HTML/JS)

폐쇄망 환경에서 동작 가능한, 간단한 엑셀 공유/수정 프로그램입니다.

## 기능
- `.xlsx`/`.xls` 파일 업로드
- 업로드 시 브라우저의 `xlsx.min.js`로 첫 번째 시트 파싱
- 파싱된 데이터를 서버 파일시스템(`data/*.json`)에 저장
- 브라우저에서 셀 수정
- 수정 내용 JSON으로 재저장

## 실행
1. 의존성 설치
```bash
npm install
```

2. 서버 실행
```bash
npm start
```

3. 접속
- `http://localhost:3000`

## 저장 구조
- `data/{id}.json`
- 예시 필드: `id`, `fileName`, `sheetName`, `rows`, `createdAt`, `updatedAt`

## API 요약
- `GET /api/files` : 저장된 문서 목록
- `POST /api/upload` : 파싱된 엑셀 데이터(JSON) 저장
- `GET /api/files/:id` : 문서 조회
- `PUT /api/files/:id` : 문서 수정 저장

## xlsx.min.js 사용
- `index.html`에서 `/xlsx.min.js`를 로드합니다.
- 서버가 `node_modules/xlsx/dist/xlsx.full.min.js`를 `/xlsx.min.js` 경로로 제공합니다.
- 따라서 최초 1회 `npm install`이 필요합니다.
