# 문서 교차 검증 시스템 (Document Cross Validation System)

사업자등록증, 견적서, 거래명세서, 검수서 간의 데이터 일치성을 자동으로 검증하는 전문적인 시스템입니다.

## 주요 기능

### 1. 다중 문서 파싱 (텍스트 및 이미지 PDF 지원)
- **사업자등록증**: 사업자등록번호, 상호, 주소, 업태, 종목 등 추출
  - **OCR 지원**: 스캔된 이미지 사업자등록증 자동 인식
- **견적서**: 공급자/공급받는자 정보, 품목, 금액 정보 추출
- **거래명세서**: 거래 정보, 품목, 금액 정보 추출
- **검수서**: 검수 정보, 품목, 금액, 검수 결과 추출

### 2. 교차 검증 항목
- **사업자등록번호**: 모든 문서 간 일치성 검증 및 체크섬 검증
- **회사 정보**: 상호, 주소, 연락처 교차 검증
- **금액 정보**: 공급가액, 세액, 총 금액 일치성 검증
- **품목 정보**: 품목 개수 및 상세 정보 비교

### 3. 검증 리포트
- **텍스트 형식**: 콘솔 출력 또는 텍스트 파일
- **HTML 형식**: 시각적이고 전문적인 웹 리포트
- **JSON 형식**: 프로그래밍 방식의 데이터 처리

### 4. 사용자 인터페이스
- **CLI**: 명령줄 인터페이스로 자동화 가능
- **GUI**: 직관적인 그래픽 인터페이스

## 시스템 아키텍처

```
document_cross_validation/
├── models/                         # 데이터 모델
│   ├── __init__.py
│   └── document_models.py         # 문서별 데이터 클래스
│
├── parsers/                        # PDF 파서
│   ├── __init__.py
│   ├── base_parser.py             # 기본 파서 클래스
│   ├── business_registration_parser.py
│   ├── quote_parser.py
│   ├── transaction_statement_parser.py
│   └── inspection_certificate_parser.py
│
├── validators/                     # 검증 로직
│   ├── __init__.py
│   ├── field_validator.py         # 필드별 검증
│   └── cross_validator.py         # 교차 검증 엔진
│
├── reports/                        # 리포트 생성
│   ├── __init__.py
│   └── validation_report.py       # 리포트 생성기
│
├── interfaces/                     # 사용자 인터페이스
│   ├── __init__.py
│   ├── cli_validator.py           # CLI 인터페이스
│   └── gui_validator.py           # GUI 인터페이스
│
├── utils/                          # 유틸리티
│   ├── __init__.py
│   └── ocr_processor.py           # OCR 처리기
│
├── tests/                          # 테스트
│   ├── __init__.py
│   └── test_validators.py
│
├── __init__.py
├── document_cross_validator.py    # 메인 시스템
├── README.md
└── OCR_GUIDE.md                   # OCR 설치 가이드
```

## 설치 방법

### 1. 필수 요구사항
- Python 3.8 이상
- pip 패키지 관리자

### 2. 기본 패키지 설치

```bash
# 기본 PDF 처리
pip install pdfplumber
```

### 3. OCR 지원 (이미지 PDF 처리)

**Python 패키지:**
```bash
pip install pytesseract pillow
```

**Tesseract OCR 엔진:**
- **Windows**: [Tesseract 다운로드](https://github.com/UB-Mannheim/tesseract/wiki)
  - 설치 시 **Korean 언어 데이터** 선택 필수
- **macOS**: `brew install tesseract tesseract-lang`
- **Linux**: `sudo apt-get install tesseract-ocr tesseract-ocr-kor`

**상세 설치 가이드**: [OCR_GUIDE.md](OCR_GUIDE.md) 참조

## 사용 방법

### 1. CLI 사용

#### 기본 사용
```bash
# 견적서와 거래명세서 검증
python -m document_cross_validation.interfaces.cli_validator \
    -q 견적서.pdf \
    -t 거래명세서.pdf

# 모든 문서 검증
python -m document_cross_validation.interfaces.cli_validator \
    -b 사업자등록증.pdf \
    -q 견적서.pdf \
    -t 거래명세서.pdf \
    -i 검수서.pdf
```

#### HTML 리포트 생성
```bash
python -m document_cross_validation.interfaces.cli_validator \
    -q 견적서.pdf \
    -t 거래명세서.pdf \
    -o validation_report.html \
    -f html
```

#### JSON 리포트 생성
```bash
python -m document_cross_validation.interfaces.cli_validator \
    -q 견적서.pdf \
    -t 거래명세서.pdf \
    -i 검수서.pdf \
    -o validation_report.json \
    -f json
```

#### 상세 정보 출력
```bash
python -m document_cross_validation.interfaces.cli_validator \
    -q 견적서.pdf \
    -t 거래명세서.pdf \
    -v
```

### 2. GUI 사용

```bash
python -m document_cross_validation.interfaces.gui_validator
```

GUI에서는 다음과 같은 작업을 수행할 수 있습니다:
1. 파일 선택: "찾아보기" 버튼으로 각 문서 선택
2. 검증 실행: "검증 실행" 버튼 클릭
3. 결과 확인: 검증 결과가 화면에 표시됨
4. 리포트 저장: 텍스트/HTML/JSON 형식으로 저장

### 3. Python 코드에서 사용

```python
from document_cross_validation import DocumentCrossValidator

# 검증기 초기화
validator = DocumentCrossValidator()

# 문서 로드
validator.load_quote('견적서.pdf')
validator.load_transaction_statement('거래명세서.pdf')
validator.load_inspection_certificate('검수서.pdf')

# 검증 실행
result = validator.validate()

# 결과 확인
print(result.get_summary())

if result.is_valid:
    print("검증 성공!")
else:
    print(f"검증 실패: 오류 {result.error_count}개")
    for error in result.errors:
        print(f"- {error}")

# HTML 리포트 저장
validator.report_generator.save_report(result, 'report.html', 'html')
```

## 검증 항목 상세

### 1. 필드 검증
- **사업자등록번호**: 형식 검증 (000-00-00000), 체크섬 검증
- **전화번호**: 형식 검증 (02-000-0000, 010-0000-0000 등)
- **금액**: 음수 검증, 범위 검증
- **날짜**: 형식 검증
- **이메일**: 형식 검증

### 2. 교차 검증
- **사업자등록번호 일치**: 모든 문서 간 사업자등록번호 일치 확인
- **회사 정보 일치**: 상호, 주소, 연락처 일치 확인
- **금액 일치**: 견적서, 거래명세서, 검수서 간 금액 일치 확인
- **품목 일치**: 품목 개수 및 상세 정보 비교

### 3. 검증 레벨
- **CRITICAL (치명적)**: 시스템 오류
- **ERROR (오류)**: 필수 항목 누락, 데이터 불일치
- **WARNING (경고)**: 선택 항목 누락, 형식 문제
- **INFO (정보)**: 참고 사항

## 리포트 형식

### 1. 텍스트 리포트
```
================================================================================
                          문서 교차 검증 결과 리포트
================================================================================

검증 시작: 2025-12-31 10:00:00
검증 완료: 2025-12-31 10:00:02
소요 시간: 2.15초

--------------------------------------------------------------------------------
전체 검증 결과
--------------------------------------------------------------------------------
검증 결과: 실패
총 검증 항목: 25개
통과: 22개 (88.0%)
실패: 3개
오류: 2개
경고: 1개

--------------------------------------------------------------------------------
오류 목록 (2개)
--------------------------------------------------------------------------------
1. [오류] 사업자등록번호: 견적서와 거래명세서의 사업자등록번호가 일치하지 않습니다
2. [오류] 총 합계 금액: 총 합계 금액이(가) 문서 간 일치하지 않습니다
```

### 2. HTML 리포트
전문적이고 시각적인 웹 리포트를 생성합니다:
- 색상으로 구분된 오류/경고/정보
- 진행률 바 표시
- 반응형 디자인
- 출력 가능한 형식

### 3. JSON 리포트
프로그래밍 방식의 처리를 위한 구조화된 데이터:
```json
{
  "is_valid": false,
  "summary": {
    "total_checks": 25,
    "passed_checks": 22,
    "failed_checks": 3,
    "success_rate": 88.0,
    "error_count": 2,
    "warning_count": 1
  },
  "errors": [
    {
      "level": "오류",
      "field_name": "사업자등록번호",
      "message": "견적서와 거래명세서의 사업자등록번호가 일치하지 않습니다",
      "expected_value": "123-45-67890",
      "actual_value": "987-65-43210"
    }
  ]
}
```

## 테스트

```bash
# 단위 테스트 실행
python -m pytest document_cross_validation/tests/

# 특정 테스트만 실행
python -m pytest document_cross_validation/tests/test_validators.py
```

## 문제 해결

### PDF 파싱 오류
- PDF가 텍스트 형식인지 확인 (이미지 PDF는 OCR 필요)
- 파일 경로가 올바른지 확인
- 파일 권한 확인

### 검증 실패
- PDF 문서의 형식이 표준적인지 확인
- 필드명이 정확한지 확인 (예: "공급자", "사업자등록번호" 등)

### 성능 문제
- 대용량 PDF의 경우 처리 시간이 길 수 있음
- 필요한 문서만 로드하여 사용

## 라이선스

이 프로젝트는 MIT 라이선스를 따릅니다.

## 기여

버그 리포트나 기능 제안은 GitHub Issues를 통해 제출해주세요.

## 버전 히스토리

### v1.0.0 (2025-12-31)
- 초기 릴리스
- 4가지 문서 타입 지원
- CLI 및 GUI 인터페이스
- 3가지 리포트 형식 (텍스트, HTML, JSON)
