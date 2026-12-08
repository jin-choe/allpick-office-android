# AllPick Office (Android / Web)

100% 오프라인으로 Microsoft Office 파일(`.docx`, `.xlsx`, `.pptx`)을 열고 수정한 뒤 다시 오피스 파일로 저장할 수 있으며, `.pdf` 뷰어까지 포함한 React + TypeScript + Capacitor 모바일 앱입니다.

## 주요 기능 (MVP v1.0)

- **Word (`.docx`) 편집기**: 열기(`mammoth`), 리치 텍스트/제목/정렬/목록/표/이미지 편집(`Tiptap`), `.docx` 파일로 다시 저장(`docx`)
- **Excel (`.xlsx`) 편집기**: 원본 스타일을 최대한 보존하며 다중 시트, 셀 서식(굵게/기울임/배경색/정렬), 수식(`SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, 사칙연산) 실시간 계산 및 `.xlsx` 다시 저장(`exceljs`)
- **PowerPoint (`.pptx`) 간단 편집기**: 원본 OOXML ZIP을 직접 패치하여 테마/이미지를 유지하면서 텍스트 수정, 폰트/색상/정렬/위치 조절, 새 텍스트 상자·이미지 추가, 슬라이드 추가/복제/삭제 후 `.pptx` 다시 저장(`jszip` + `pptxgenjs`)
- **PDF (`.pdf`) 뷰어**: 고해상도(HiDPI) 오프라인 렌더링, 확대/축소, 90도 회전, 페이지 이동, 문서 내 텍스트 검색(`pdfjs-dist`)
- **오프라인 최근 파일 보관**: IndexedDB 로컬 저장소 + 샘플 파일 4종 즉시 생성 체험

## 실행 방법

### 1. 웹 브라우저에서 바로 테스트
```bash
npm install
npm run dev
```

### 2. Android 프로젝트 동기화 및 빌드
```bash
npm run cap:sync
npm run cap:open
```
Android Studio가 열리면:
- 디버그 실행: 상단 `Run (▶)` 버튼으로 에뮬레이터 또는 USB 연결 기기에서 테스트
- 플레이스토어 출시용 AAB 생성: `Build > Generate Signed Bundle / APK > Android App Bundle (.aab)`

## 라이선스 및 플레이스토어 출시 참고
- 사용된 핵심 라이브러리는 모두 **MIT / Apache-2.0 / BSD** 계열로 무료·상용 배포에 안전합니다.
- 위험 권한(`MANAGE_EXTERNAL_STORAGE`) 대신 안드로이드 표준 파일 선택기(SAF) + `Documents/AllPickOffice` 저장 및 시스템 공유 시트(`@capacitor/share`)를 사용하도록 구성되어 있습니다.
