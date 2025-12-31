#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - OCR 처리기
이미지 PDF에서 텍스트를 추출합니다.
"""

import io
from typing import Optional, List
from PIL import Image, ImageEnhance, ImageFilter
import pdfplumber

try:
    import pytesseract
    TESSERACT_AVAILABLE = True
except ImportError:
    TESSERACT_AVAILABLE = False


class OCRProcessor:
    """OCR 처리기"""

    def __init__(self, tesseract_path: Optional[str] = None, lang: str = 'kor+eng'):
        """
        OCR 처리기 초기화

        Args:
            tesseract_path: Tesseract 실행 파일 경로 (None이면 자동 탐지)
            lang: OCR 언어 (기본값: 한국어+영어)
        """
        if not TESSERACT_AVAILABLE:
            raise ImportError(
                "pytesseract가 설치되지 않았습니다. "
                "pip install pytesseract 명령으로 설치해주세요. "
                "또한 Tesseract OCR 엔진도 설치되어야 합니다."
            )

        self.lang = lang

        # Tesseract 경로 설정
        if tesseract_path:
            pytesseract.pytesseract.tesseract_cmd = tesseract_path

    def extract_text_from_pdf(self, file_path: str, use_ocr: bool = True) -> str:
        """
        PDF에서 텍스트 추출 (텍스트 또는 OCR)

        Args:
            file_path: PDF 파일 경로
            use_ocr: OCR 사용 여부 (True: 자동 감지, False: 텍스트만)

        Returns:
            추출된 텍스트
        """
        try:
            with pdfplumber.open(file_path) as pdf:
                all_text = []

                for page_num, page in enumerate(pdf.pages, 1):
                    # 먼저 텍스트 추출 시도
                    text = page.extract_text()

                    # 텍스트가 없거나 매우 적으면 OCR 사용
                    if use_ocr and (not text or len(text.strip()) < 20):
                        print(f"페이지 {page_num}: 텍스트가 부족하여 OCR 사용")
                        ocr_text = self._ocr_from_page(page)
                        if ocr_text:
                            all_text.append(ocr_text)
                    elif text:
                        all_text.append(text)

                return "\n".join(all_text)

        except Exception as e:
            raise ValueError(f"PDF 처리 실패: {str(e)}")

    def _ocr_from_page(self, page) -> str:
        """
        PDF 페이지에서 OCR 수행

        Args:
            page: pdfplumber page 객체

        Returns:
            OCR 결과 텍스트
        """
        try:
            # 페이지를 이미지로 변환
            image = page.to_image(resolution=300)
            pil_image = image.original

            # 이미지 전처리
            processed_image = self._preprocess_image(pil_image)

            # OCR 수행
            text = pytesseract.image_to_string(
                processed_image,
                lang=self.lang,
                config='--psm 6'  # 단일 블록 텍스트로 가정
            )

            return text

        except Exception as e:
            print(f"OCR 오류: {str(e)}")
            return ""

    def _preprocess_image(self, image: Image.Image) -> Image.Image:
        """
        OCR을 위한 이미지 전처리

        Args:
            image: PIL Image 객체

        Returns:
            전처리된 이미지
        """
        # 그레이스케일 변환
        if image.mode != 'L':
            image = image.convert('L')

        # 대비 향상
        enhancer = ImageEnhance.Contrast(image)
        image = enhancer.enhance(2.0)

        # 선명도 향상
        enhancer = ImageEnhance.Sharpness(image)
        image = enhancer.enhance(2.0)

        # 노이즈 제거
        image = image.filter(ImageFilter.MedianFilter(size=3))

        # 이진화 (Binarization)
        threshold = 128
        image = image.point(lambda p: 255 if p > threshold else 0)

        return image

    def extract_text_from_image(self, image_path: str) -> str:
        """
        이미지 파일에서 직접 텍스트 추출

        Args:
            image_path: 이미지 파일 경로

        Returns:
            OCR 결과 텍스트
        """
        try:
            # 이미지 로드
            image = Image.open(image_path)

            # 전처리
            processed_image = self._preprocess_image(image)

            # OCR 수행
            text = pytesseract.image_to_string(
                processed_image,
                lang=self.lang,
                config='--psm 6'
            )

            return text

        except Exception as e:
            raise ValueError(f"이미지 OCR 실패: {str(e)}")

    def is_image_pdf(self, file_path: str) -> bool:
        """
        PDF가 이미지 기반인지 확인

        Args:
            file_path: PDF 파일 경로

        Returns:
            이미지 PDF 여부
        """
        try:
            with pdfplumber.open(file_path) as pdf:
                # 첫 페이지 확인
                if pdf.pages:
                    first_page = pdf.pages[0]
                    text = first_page.extract_text()

                    # 텍스트가 거의 없으면 이미지 PDF로 판단
                    if not text or len(text.strip()) < 20:
                        return True

            return False

        except Exception:
            return False

    @staticmethod
    def check_tesseract_installed() -> bool:
        """
        Tesseract가 설치되어 있는지 확인

        Returns:
            설치 여부
        """
        if not TESSERACT_AVAILABLE:
            return False

        try:
            pytesseract.get_tesseract_version()
            return True
        except Exception:
            return False

    @staticmethod
    def get_tesseract_languages() -> List[str]:
        """
        사용 가능한 Tesseract 언어 목록

        Returns:
            언어 코드 리스트
        """
        if not TESSERACT_AVAILABLE:
            return []

        try:
            langs = pytesseract.get_languages()
            return langs
        except Exception:
            return []
