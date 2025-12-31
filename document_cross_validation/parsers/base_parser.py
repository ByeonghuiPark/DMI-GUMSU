#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 기본 파서
모든 문서 파서의 기본 클래스
"""

import re
from abc import ABC, abstractmethod
from typing import Optional, Any
import pdfplumber


class BaseParser(ABC):
    """PDF 문서 파서 기본 클래스"""

    def __init__(self, use_ocr: bool = True, tesseract_path: Optional[str] = None):
        """
        기본 파서 초기화

        Args:
            use_ocr: OCR 사용 여부 (이미지 PDF인 경우)
            tesseract_path: Tesseract 실행 파일 경로
        """
        self.raw_text: Optional[str] = None
        self.use_ocr = use_ocr
        self.tesseract_path = tesseract_path
        self.ocr_processor = None

        # OCR이 필요한 경우에만 초기화
        if use_ocr:
            try:
                from ..utils.ocr_processor import OCRProcessor
                self.ocr_processor = OCRProcessor(tesseract_path=tesseract_path)
            except ImportError:
                print("경고: OCR 사용을 위해 pytesseract와 Pillow를 설치하세요.")
                print("pip install pytesseract pillow")
                self.use_ocr = False

    def extract_text_from_pdf(self, file_path: str) -> str:
        """
        PDF 파일에서 텍스트 추출 (OCR 자동 감지)

        Args:
            file_path: PDF 파일 경로

        Returns:
            추출된 전체 텍스트
        """
        try:
            # OCR 사용 가능하면 OCR 프로세서 사용
            if self.use_ocr and self.ocr_processor:
                self.raw_text = self.ocr_processor.extract_text_from_pdf(
                    file_path, use_ocr=True
                )
                return self.raw_text

            # 기본 텍스트 추출
            with pdfplumber.open(file_path) as pdf:
                pages_text = []
                for page in pdf.pages:
                    text = page.extract_text()
                    if text:
                        pages_text.append(text)

                self.raw_text = "\n".join(pages_text)

                # 텍스트가 거의 없는 경우 경고
                if not self.raw_text or len(self.raw_text.strip()) < 20:
                    print("경고: PDF에서 추출된 텍스트가 매우 적습니다.")
                    print("이미지 PDF인 경우 OCR을 사용하세요: use_ocr=True")

                return self.raw_text
        except Exception as e:
            raise ValueError(f"PDF 파일 읽기 실패: {str(e)}")

    @abstractmethod
    def parse(self, file_path: str) -> Any:
        """
        PDF 파일 파싱 (구현 필요)

        Args:
            file_path: PDF 파일 경로

        Returns:
            파싱된 문서 객체
        """
        pass

    def _find_pattern(self, pattern: str, text: Optional[str] = None) -> Optional[str]:
        """
        정규식 패턴으로 텍스트 검색

        Args:
            pattern: 정규식 패턴
            text: 검색할 텍스트 (None이면 self.raw_text 사용)

        Returns:
            찾은 텍스트 또는 None
        """
        search_text = text if text is not None else self.raw_text
        if not search_text:
            return None

        match = re.search(pattern, search_text, re.IGNORECASE | re.MULTILINE)
        return match.group(1).strip() if match else None

    def _find_all_patterns(self, pattern: str, text: Optional[str] = None) -> list:
        """
        정규식 패턴으로 모든 매칭 텍스트 검색

        Args:
            pattern: 정규식 패턴
            text: 검색할 텍스트 (None이면 self.raw_text 사용)

        Returns:
            찾은 텍스트 리스트
        """
        search_text = text if text is not None else self.raw_text
        if not search_text:
            return []

        return re.findall(pattern, search_text, re.IGNORECASE | re.MULTILINE)

    def _extract_registration_number(self, text: Optional[str] = None) -> Optional[str]:
        """
        사업자등록번호 추출 (000-00-00000 형식)

        Args:
            text: 검색할 텍스트

        Returns:
            사업자등록번호 또는 None
        """
        patterns = [
            r'사업자\s*등록\s*번호\s*[:\s]*(\d{3}[-]?\d{2}[-]?\d{5})',
            r'등록\s*번호\s*[:\s]*(\d{3}[-]?\d{2}[-]?\d{5})',
            r'사업자\s*번호\s*[:\s]*(\d{3}[-]?\d{2}[-]?\d{5})',
            r'(\d{3}[-]\d{2}[-]\d{5})',
        ]

        for pattern in patterns:
            result = self._find_pattern(pattern, text)
            if result:
                # 하이픈 제거 후 재포맷
                digits = ''.join(filter(str.isdigit, result))
                if len(digits) == 10:
                    return f"{digits[:3]}-{digits[3:5]}-{digits[5:]}"

        return None

    def _extract_phone_number(self, text: Optional[str] = None,
                              context: Optional[str] = None) -> Optional[str]:
        """
        전화번호 추출

        Args:
            text: 검색할 텍스트
            context: 컨텍스트 키워드 (예: "전화", "연락처")

        Returns:
            전화번호 또는 None
        """
        if context:
            patterns = [
                rf'{context}\s*[:\s]*(\d{{2,4}}[-]?\d{{3,4}}[-]?\d{{4}})',
                rf'{context}\s*[:\s]*(\d{{10,11}})',
            ]
        else:
            patterns = [
                r'전화\s*[:\s]*(\d{2,4}[-]?\d{3,4}[-]?\d{4})',
                r'연락처\s*[:\s]*(\d{2,4}[-]?\d{3,4}[-]?\d{4})',
                r'TEL\s*[:\s]*(\d{2,4}[-]?\d{3,4}[-]?\d{4})',
                r'(\d{2,4}[-]\d{3,4}[-]\d{4})',
            ]

        for pattern in patterns:
            result = self._find_pattern(pattern, text)
            if result:
                # 하이픈 제거 후 재포맷
                digits = ''.join(filter(str.isdigit, result))
                if len(digits) == 10:
                    return f"{digits[:3]}-{digits[3:6]}-{digits[6:]}"
                elif len(digits) == 11:
                    return f"{digits[:3]}-{digits[3:7]}-{digits[7:]}"
                elif len(digits) == 9:
                    return f"{digits[:2]}-{digits[2:5]}-{digits[5:]}"
                return result

        return None

    def _extract_amount(self, text: Optional[str] = None,
                       keyword: Optional[str] = None) -> Optional[int]:
        """
        금액 추출

        Args:
            text: 검색할 텍스트
            keyword: 키워드 (예: "합계", "공급가액")

        Returns:
            금액 (정수) 또는 None
        """
        if keyword:
            pattern = rf'{keyword}\s*[:\s]*([0-9,]+)'
        else:
            pattern = r'([0-9,]+)\s*원'

        result = self._find_pattern(pattern, text)
        if result:
            # 콤마 제거 후 정수 변환
            try:
                return int(result.replace(',', ''))
            except ValueError:
                return None

        return None

    def _extract_date(self, text: Optional[str] = None,
                     keyword: Optional[str] = None) -> Optional[str]:
        """
        날짜 추출

        Args:
            text: 검색할 텍스트
            keyword: 키워드 (예: "작성일", "발행일")

        Returns:
            날짜 문자열 또는 None
        """
        if keyword:
            patterns = [
                rf'{keyword}\s*[:\s]*(\d{{4}}[-./]\d{{1,2}}[-./]\d{{1,2}})',
                rf'{keyword}\s*[:\s]*(\d{{4}}\s*년\s*\d{{1,2}}\s*월\s*\d{{1,2}}\s*일)',
            ]
        else:
            patterns = [
                r'(\d{4}[-./]\d{1,2}[-./]\d{1,2})',
                r'(\d{4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일)',
            ]

        for pattern in patterns:
            result = self._find_pattern(pattern, text)
            if result:
                return result

        return None

    def _clean_text(self, text: str) -> str:
        """
        텍스트 정리 (공백 제거, 특수문자 정리)

        Args:
            text: 정리할 텍스트

        Returns:
            정리된 텍스트
        """
        if not text:
            return ""

        # 연속된 공백을 하나로
        text = re.sub(r'\s+', ' ', text)
        # 앞뒤 공백 제거
        text = text.strip()

        return text
