# 문서보기 (PWA)

hwpx · hwp · docx · xlsx · pptx 문서를 스마트폰에서 광고 없이 여는 뷰어입니다.
문서는 기기 안에서만 처리되며 서버로 전송되지 않습니다.

## 실행

```
npm install
npm run dev      # 개발용 (http://localhost:5173)
npm run build    # 배포용 파일을 dist/ 에 만든다
npm run preview  # 만든 dist/ 를 미리 본다
```

`dist/` 폴더를 https 주소로 올리면 휴대폰에서 "홈 화면에 추가"로 설치할 수 있습니다.

## 구성

- `src/main.ts` — 화면 흐름(열기, 최근 문서, 확대, 찾기, 공유로 받기)
- `src/viewers/` — 형식별 뷰어 (docx-preview, ExcelJS+SSF, pptx-preview, rhwp)
- `src/sw.ts` — 오프라인 보관과 안드로이드 "공유" 수신
- `scripts/make-icons.mjs` — 앱 아이콘 생성
- `samples/` — 시험용 샘플 문서(배포본에는 들어가지 않음)

## 알려진 한계

- 한글 문서 엔진(약 29MB)은 hwp/hwpx를 처음 열 때 한 번 내려받습니다.
- 한글 문서는 글자가 낱자로 그려져 "찾기"가 동작하지 않습니다.
- pptx는 일부 도구가 만든 파일(예: pptxgenjs 출력)을 해석하지 못할 수 있습니다.
- xlsx의 차트·그림은 표시하지 않습니다.
