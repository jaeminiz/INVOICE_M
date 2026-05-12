# 마르센 인보이스 자동 생성 앱 사용 매뉴얼

이 앱은 작업요청서 또는 견적서 내용을 분석해서 공식 인보이스 양식 `invoice_output_1.xls`에 필요한 셀 값만 채운 뒤 Excel `.xls`와 PDF를 생성합니다.

## 1. 실행 전 준비

### 필수 조건

- Windows PC
- Microsoft Excel 설치
- Node.js 설치
- 공식 템플릿 파일 존재:
  - `D:\INBOX_WP\98. CODEX\invoice_output_1.xls`

### 이미지/PDF 스캔 분석을 사용할 경우

이미지 파일 또는 스캔 PDF를 분석하려면 Gemini API 키가 필요합니다.

1. `D:\INBOX_WP\98. CODEX\INVOICE_M\.env.example` 파일을 복사합니다.
2. 복사한 파일명을 `.env`로 변경합니다.
3. `.env` 파일에 API 키를 입력합니다.

```env
GEMINI_API_KEY=여기에_API_키_입력
PORT=4173
```

API 키가 없으면 텍스트, Excel, 텍스트 추출 가능한 PDF만 사용할 수 있습니다. 이미지와 스캔 PDF 분석은 비활성화됩니다.

## 2. 앱 실행 방법

### 일반 실행

1. `D:\INBOX_WP\98. CODEX\INVOICE_M` 폴더를 엽니다.
2. `start-app.cmd` 파일을 더블클릭합니다.
3. 서버가 준비되면 브라우저가 자동으로 열립니다.
4. 브라우저 주소가 아래와 같은지 확인합니다.

```text
http://127.0.0.1:4173
```

### 명령어로 실행

PowerShell 또는 CMD에서 아래 명령을 실행합니다.

```bat
cd /d "D:\INBOX_WP\98. CODEX\INVOICE_M"
npm run app
```

브라우저에서 아래 주소를 엽니다.

```text
http://127.0.0.1:4173
```

### 개발 모드 실행

프론트 화면을 개발하면서 확인할 때만 사용합니다.

```bat
cd /d "D:\INBOX_WP\98. CODEX\INVOICE_M"
npm run dev
```

주의: 실제 Excel/PDF 저장은 서버 API가 필요하므로 실사용은 `start-app.cmd` 또는 `npm run app`을 사용하십시오.

## 3. 사용 방법

### 1단계: 발행 순번 입력

좌측 패널의 `당일 발행 순번`에 1부터 99까지 숫자를 입력합니다.

예시:

```text
1
```

인보이스 번호는 아래 형식으로 생성됩니다.

```text
MS-IV-요청일자KJT순번_I_V1
```

예시:

```text
MS-IV-260101KJT01_I_V1
```

### 2단계: 인보이스 일자 입력

`인보이스 일자`에 실제 발행일을 입력합니다.

예시:

```text
2026-03-12
```

생성 파일에서는 템플릿의 `N6` 셀에 입력됩니다.

### 3단계: 작업요청서/견적서 입력

아래 방법 중 하나 또는 여러 개를 사용할 수 있습니다.

- 작업요청서 내용을 텍스트 박스에 붙여넣기
- Excel 파일 업로드
- PDF 파일 업로드
- 이미지 파일 업로드
- 파일을 업로드 영역에 드래그 앤 드롭

지원 파일 형식:

```text
.txt, .csv, .xlsx, .xls, .pdf, .png, .jpg, .jpeg, .webp
```

### 4단계: 인보이스 자동 생성

`인보이스 자동 생성` 버튼을 클릭합니다.

앱은 입력 자료에서 아래 정보를 추출합니다.

- 수신자
- 고객사
- 인보이스 일자
- Invoice No.
- Project No.
- Order No.
- 품목명
- 수량
- 단가
- 합계
- 총액

분석 완료 후 우측 미리보기 영역에서 추출 결과를 확인합니다.

### 5단계: Excel 저장

`Excel 저장` 버튼을 클릭하면 `.xls` 파일이 다운로드됩니다.

생성 방식:

- 원본 `invoice_output_1.xls`를 복사
- 복사본의 지정 셀에 값만 입력
- 기존 서식, 병합, 로고, 스탬프, 비고, 푸터, 인쇄 설정 유지

### 6단계: PDF 저장

`PDF 저장` 버튼을 클릭하면 `.pdf` 파일이 다운로드됩니다.

PDF는 Excel COM의 `ExportAsFixedFormat` 기능으로 생성됩니다. 따라서 Microsoft Excel이 설치되어 있어야 합니다.

## 4. 템플릿 입력 셀

앱은 공식 템플릿에서 아래 셀만 입력합니다.

| 셀 범위 | 내용 |
| --- | --- |
| `H6` | 수신자 |
| `H7` | 고객사 |
| `N6` | 인보이스 일자 |
| `H20` | Invoice No. |
| `H21` | Project No. |
| `H22` | Order No. |
| `A27:A48` | 번호/그룹 번호 |
| `E27:E48` | 제품 및 사양 |
| `K27:K48` | 수량 |
| `L27:L48` | 단가 |
| `O27:O48` | 합계 |
| `Q27:Q48` | 비고 |
| `O51` | 총액 |

품목 영역은 `A27:Q48` 범위만 사용합니다. 22줄을 초과하면 파일 생성을 중단합니다.

## 5. 데이터 처리 규칙

- 총액은 항상 `수량 x 단가` 기준으로 재계산합니다.
- 입력 문서의 금액과 계산 금액이 다르면 계산 금액을 우선합니다.
- 금액 불일치는 경고 메시지로 표시합니다.
- 누락된 필드는 빈칸 또는 `[정보 없음]`으로 표시합니다.
- 여러 문서를 동시에 넣었을 때 서로 다른 값이 발견되면 경고로 표시합니다.
- 최종 Excel/PDF는 항상 `invoice_output_1.xls` 기반으로 생성됩니다.

## 6. 오류 메시지와 조치

### 서버 미실행

증상:

```text
Failed to fetch
```

조치:

1. `start-app.cmd`를 다시 실행합니다.
2. 브라우저에서 `http://127.0.0.1:4173/health`를 열어 서버 상태를 확인합니다.

정상 응답 예시:

```json
{"ok":true,"template":true,"aiVision":false}
```

### API 키 없음

증상:

```text
이미지/PDF 비전 분석을 사용하려면 서버 .env에 GEMINI_API_KEY가 필요합니다.
```

조치:

1. `.env` 파일을 생성합니다.
2. `GEMINI_API_KEY`를 입력합니다.
3. 앱을 재시작합니다.

### 지원하지 않는 파일 형식

지원 확장자만 업로드합니다.

```text
.txt, .csv, .xlsx, .xls, .pdf, .png, .jpg, .jpeg, .webp
```

### 품목 수 초과

증상:

```text
품목이 양식 범위를 초과함
```

조치:

- 인보이스 템플릿은 `A27:Q48`의 22줄만 사용합니다.
- 품목 또는 주석 줄을 22줄 이하로 줄인 뒤 다시 생성합니다.

### Excel/PDF 생성 실패

확인 항목:

- Microsoft Excel 설치 여부
- `invoice_output_1.xls` 파일 존재 여부
- 생성 파일이 이미 Excel에서 열려 있는지 여부
- `generated` 폴더 쓰기 권한

## 7. 파일 위치

### 앱 폴더

```text
D:\INBOX_WP\98. CODEX\INVOICE_M
```

### 공식 템플릿

```text
D:\INBOX_WP\98. CODEX\invoice_output_1.xls
```

### 생성 파일 임시 저장 폴더

```text
D:\INBOX_WP\98. CODEX\INVOICE_M\generated
```

브라우저에서 저장한 파일은 사용자의 다운로드 폴더에도 저장됩니다.

## 8. 점검 명령어

### 빌드 확인

```bat
cd /d "D:\INBOX_WP\98. CODEX\INVOICE_M"
npm run build
```

### 서버만 실행

```bat
cd /d "D:\INBOX_WP\98. CODEX\INVOICE_M"
npm run server
```

### 서버 상태 확인

브라우저에서 아래 주소를 엽니다.

```text
http://127.0.0.1:4173/health
```

## 9. 운영 시 주의사항

- `invoice_output_1.xls` 파일명과 위치를 변경하지 마십시오.
- 템플릿의 셀 병합, 이미지, 인쇄 설정은 앱에서 수정하지 않습니다.
- 이미지 분석 품질은 원본 이미지 해상도와 기울기, 흐림 정도에 영향을 받습니다.
- 스캔 PDF는 API 키가 없으면 분석할 수 없습니다.
- Excel/PDF 저장 버튼은 분석 결과가 있어야 정상 동작합니다.
