#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 사업자등록증 파서
"""

import re
from typing import Optional
from .base_parser import BaseParser
from ..models.document_models import BusinessRegistration


class BusinessRegistrationParser(BaseParser):
    """사업자등록증 파서"""

    def parse(self, file_path: str) -> BusinessRegistration:
        """
        사업자등록증 PDF 파싱

        Args:
            file_path: PDF 파일 경로

        Returns:
            BusinessRegistration 객체
        """
        # PDF에서 텍스트 추출
        text = self.extract_text_from_pdf(file_path)

        # BusinessRegistration 객체 생성
        doc = BusinessRegistration(file_path=file_path, raw_text=text)

        # 사업자등록번호 추출
        doc.registration_number = self._extract_registration_number()

        # 상호(법인명) 추출
        doc.company_name = self._extract_company_name()

        # 대표자명 추출
        doc.ceo_name = self._extract_ceo_name()

        # 개업일 추출
        doc.opening_date = self._extract_opening_date()

        # 사업장 주소 추출
        doc.address = self._extract_address()

        # 업태 추출
        doc.business_type = self._extract_business_type()

        # 종목 추출
        doc.business_item = self._extract_business_item()

        # 전화번호 추출
        doc.phone = self._extract_phone_number()

        return doc

    def _extract_company_name(self) -> Optional[str]:
        """상호(법인명) 추출"""
        patterns = [
            r'상\s*호\s*[\(]?법인명[\)]?\s*[:\s]*([^\n]+)',
            r'법\s*인\s*명\s*[:\s]*([^\n]+)',
            r'상\s*호\s*[:\s]*([^\n]+)',
        ]

        for pattern in patterns:
            result = self._find_pattern(pattern)
            if result:
                return self._clean_text(result)

        return None

    def _extract_ceo_name(self) -> Optional[str]:
        """대표자명 추출"""
        patterns = [
            r'대\s*표\s*자\s*[:\s]*([가-힣]{2,5})',
            r'성\s*명\s*[:\s]*([가-힣]{2,5})',
            r'대표\s*[:\s]*([가-힣]{2,5})',
        ]

        for pattern in patterns:
            result = self._find_pattern(pattern)
            if result:
                return self._clean_text(result)

        return None

    def _extract_opening_date(self) -> Optional[str]:
        """개업일 추출"""
        patterns = [
            r'개\s*업\s*년?월?일\s*[:\s]*(\d{4}[-./년\s]*\d{1,2}[-./월\s]*\d{1,2}일?)',
            r'설\s*립\s*일\s*[:\s]*(\d{4}[-./년\s]*\d{1,2}[-./월\s]*\d{1,2}일?)',
        ]

        for pattern in patterns:
            result = self._find_pattern(pattern)
            if result:
                return self._clean_text(result)

        return None

    def _extract_address(self) -> Optional[str]:
        """사업장 주소 추출"""
        patterns = [
            r'사업장\s*소재지\s*[:\s]*([^\n]+)',
            r'본\s*점\s*소재지\s*[:\s]*([^\n]+)',
            r'주\s*소\s*[:\s]*([^\n]+)',
        ]

        for pattern in patterns:
            result = self._find_pattern(pattern)
            if result:
                return self._clean_text(result)

        return None

    def _extract_business_type(self) -> Optional[str]:
        """업태 추출"""
        pattern = r'업\s*태\s*[:\s]*([^\n]+)'
        result = self._find_pattern(pattern)
        if result:
            return self._clean_text(result)

        return None

    def _extract_business_item(self) -> Optional[str]:
        """종목 추출"""
        pattern = r'종\s*목\s*[:\s]*([^\n]+)'
        result = self._find_pattern(pattern)
        if result:
            return self._clean_text(result)

        return None
