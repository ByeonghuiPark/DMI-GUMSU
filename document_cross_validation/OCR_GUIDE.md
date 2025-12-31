# OCR 설치 및 사용 가이드

이미지 PDF (스캔된 사업자등록증 등)를 처리하기 위한 OCR 설정 가이드입니다.

## Tesseract OCR 설치

### Windows

1. **Tesseract 다운로드**
   - https://github.com/UB-Mannheim/tesseract/wiki
   - `tesseract-ocr-w64-setup-v5.3.0.exe` 다운로드

2. **설치**
   - 설치 시 **"Additional language data"**에서 **Korean** 선택 필수
   - 기본 설치 경로: `C:\Program Files\Tesseract-OCR\`

3. **환경 변수 설정** (선택사항)
   - 시스템 PATH에 `C:\Program Files\Tesseract-OCR\` 추가
   - 또는 프로그램에서 직접 경로 지정

### macOS

```bash
# Homebrew 사용
brew install tesseract

# 한글 언어 데이터 추가
brew install tesseract-lang
```

### Linux (Ubuntu/Debian)

```bash
# Tesseract 설치
sudo apt-get update
sudo apt-get install tesseract-ocr

# 한글 언어 데이터 설치
sudo apt-get install tesseract-ocr-kor
```

## Python 패키지 설치

```bash
pip install pytesseract pillow
```

## 사용 방법

### 1. 자동 OCR (기본)

시스템이 자동으로 이미지 PDF를 감지하여 OCR을 사용합니다.

```python
from document_cross_validation import DocumentCrossValidator

# OCR 자동 사용 (기본값)
validator = DocumentCrossValidator(use_ocr=True)
validator.load_business_registration('사업자등록증_이미지.pdf')
```

### 2. Tesseract 경로 직접 지정

```python
validator = DocumentCrossValidator(
    use_ocr=True,
    tesseract_path=r'C:\Program Files\Tesseract-OCR\tesseract.exe'
)
```

### 3. CLI에서 사용

```bash
# 기본 (OCR 자동 사용)
python -m document_cross_validation.interfaces.cli_validator \
    -b 사업자등록증_이미지.pdf \
    -q 견적서.pdf

# Tesseract 경로 지정
python -m document_cross_validation.interfaces.cli_validator \
    -b 사업자등록증_이미지.pdf \
    --tesseract-path "C:\Program Files\Tesseract-OCR\tesseract.exe"

# OCR 비활성화 (텍스트 PDF만 처리)
python -m document_cross_validation.interfaces.cli_validator \
    -q 견적서.pdf \
    --no-ocr
```

## OCR 동작 방식

1. **자동 감지**: PDF에서 텍스트 추출 시도
2. **OCR 사용**: 텍스트가 20자 미만이면 자동으로 OCR 실행
3. **이미지 전처리**:
   - 그레이스케일 변환
   - 대비 및 선명도 향상
   - 노이즈 제거
   - 이진화
4. **한글+영문 OCR**: 한국어와 영어 동시 인식

## 성능 최적화

### 고해상도 처리
OCR은 300 DPI 해상도로 이미지를 처리합니다. 더 나은 결과를 위해:

```python
# 고해상도 스캔 사용 (권장: 300 DPI 이상)
# PDF 생성 시 고품질 설정 사용
```

### 처리 시간
- 텍스트 PDF: 즉시 (~1초)
- 이미지 PDF (OCR): 페이지당 2-5초

## 문제 해결

### 1. "pytesseract not found" 오류

```bash
pip install pytesseract pillow
```

### 2. "TesseractNotFoundError" 오류

**Windows:**
```python
# Tesseract 경로 직접 지정
validator = DocumentCrossValidator(
    tesseract_path=r'C:\Program Files\Tesseract-OCR\tesseract.exe'
)
```

**macOS/Linux:**
```bash
# Tesseract 설치 확인
which tesseract

# 설치되지 않은 경우
brew install tesseract  # macOS
sudo apt-get install tesseract-ocr  # Linux
```

### 3. 한글 인식 안 됨

**Windows:**
- Tesseract 재설치 시 "Korean" 언어 데이터 선택

**macOS:**
```bash
brew install tesseract-lang
```

**Linux:**
```bash
sudo apt-get install tesseract-ocr-kor
```

**확인:**
```bash
# 설치된 언어 확인
tesseract --list-langs
# 출력에 'kor' 포함되어야 함
```

### 4. OCR 정확도 낮음

- **원본 품질 향상**: 300 DPI 이상 스캔
- **이미지 정리**: 구겨짐, 얼룩 제거
- **명암 조절**: 명확한 흑백 대비

## OCR 테스트

```python
from document_cross_validation.utils import OCRProcessor

# OCR 프로세서 초기화
ocr = OCRProcessor()

# Tesseract 설치 확인
if ocr.check_tesseract_installed():
    print("✓ Tesseract 설치됨")

    # 사용 가능한 언어 확인
    languages = ocr.get_tesseract_languages()
    print(f"사용 가능한 언어: {languages}")

    if 'kor' in languages:
        print("✓ 한국어 지원")
    else:
        print("✗ 한국어 미지원 - 언어 데이터 설치 필요")
else:
    print("✗ Tesseract 미설치")
```

## 추천 설정

### 일반 사용
```python
# 자동 OCR (기본값)
validator = DocumentCrossValidator()
```

### 텍스트 PDF만 (OCR 불필요)
```python
# OCR 비활성화로 성능 향상
validator = DocumentCrossValidator(use_ocr=False)
```

### 이미지 PDF 전용
```python
# 모든 PDF를 OCR 처리
validator = DocumentCrossValidator(
    use_ocr=True,
    tesseract_path=r'C:\Program Files\Tesseract-OCR\tesseract.exe'
)
```
