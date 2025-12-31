#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 견적서 파서
"""

import re
from typing import Optional, List
from .base_parser import BaseParser
from ..models.document_models import Quote, CompanyInfo, Item


class QuoteParser(BaseParser):
    """견적서 파서"""

    def parse(self, file_path: str) -> Quote:
        """
        견적서 PDF 파싱

        Args:
            file_path: PDF 파일 경로

        Returns:
            Quote 객체
        """
        # PDF에서 텍스트 추출
        text = self.extract_text_from_pdf(file_path)

        # Quote 객체 생성
        doc = Quote(file_path=file_path, raw_text=text)

        # 견적서 번호 추출
        doc.quote_number = self._extract_quote_number()

        # 견적일 추출
        doc.quote_date = self._extract_date(keyword="견적일|작성일")

        # 유효기간 추출
        doc.valid_until = self._extract_date(keyword="유효기간|만료일")

        # 공급자 정보 추출
        doc.supplier = self._extract_supplier_info()

        # 공급받는자 정보 추출
        doc.buyer = self._extract_buyer_info()

        # 품목 정보 추출
        doc.items = self._extract_items()

        # 금액 정보 추출
        doc.total_supply_amount = self._extract_amount(keyword="공급가액|공급가|합계")
        doc.total_tax_amount = self._extract_amount(keyword="세액|부가세|VAT")
        doc.total_amount = self._extract_amount(keyword="총\s*합계|총\s*금액|합계\s*금액")

        # 비고 추출
        doc.note = self._extract_note()

        # 지불 조건 추출
        doc.payment_terms = self._extract_payment_terms()

        # 납품 조건 추출
        doc.delivery_terms = self._extract_delivery_terms()

        return doc

    def _extract_quote_number(self) -> Optional[str]:
        """견적서 번호 추출"""
        patterns = [
            r'견적\s*[서]?\s*번호\s*[:\s]*([A-Z0-9\-]+)',
            r'견적\s*No\s*[:\s.]*([A-Z0-9\-]+)',
            r'Quote\s*No\s*[:\s.]*([A-Z0-9\-]+)',
        ]

        for pattern in patterns:
            result = self._find_pattern(pattern)
            if result:
                return self._clean_text(result)

        return None

    def _extract_supplier_info(self) -> CompanyInfo:
        """공급자 정보 추출"""
        company = CompanyInfo()

        # 공급자 섹션 찾기
        supplier_section = self._find_supplier_section()

        if supplier_section:
            company.registration_number = self._extract_registration_number(supplier_section)
            company.company_name = self._find_pattern(r'상\s*호\s*[:\s]*([^\n]+)', supplier_section)
            company.ceo_name = self._find_pattern(r'대\s*표\s*[자]?\s*[:\s]*([가-힣]{2,5})', supplier_section)
            company.address = self._find_pattern(r'주\s*소\s*[:\s]*([^\n]+)', supplier_section)
            company.phone = self._extract_phone_number(supplier_section)
            company.email = self._find_pattern(r'[Ee]-?[Mm]ail\s*[:\s]*([^\s]+@[^\s]+)', supplier_section)
            company.business_type = self._find_pattern(r'업\s*태\s*[:\s]*([^\n]+)', supplier_section)
            company.business_item = self._find_pattern(r'종\s*목\s*[:\s]*([^\n]+)', supplier_section)

        return company

    def _extract_buyer_info(self) -> CompanyInfo:
        """공급받는자 정보 추출"""
        company = CompanyInfo()

        # 공급받는자 섹션 찾기
        buyer_section = self._find_buyer_section()

        if buyer_section:
            company.registration_number = self._extract_registration_number(buyer_section)
            company.company_name = self._find_pattern(r'상\s*호\s*[:\s]*([^\n]+)', buyer_section)
            company.ceo_name = self._find_pattern(r'대\s*표\s*[자]?\s*[:\s]*([가-힣]{2,5})', buyer_section)
            company.address = self._find_pattern(r'주\s*소\s*[:\s]*([^\n]+)', buyer_section)
            company.phone = self._extract_phone_number(buyer_section)
            company.email = self._find_pattern(r'[Ee]-?[Mm]ail\s*[:\s]*([^\s]+@[^\s]+)', buyer_section)

        return company

    def _find_supplier_section(self) -> Optional[str]:
        """공급자 섹션 텍스트 추출"""
        if not self.raw_text:
            return None

        # 공급자 ~ 공급받는자 사이 텍스트 추출
        match = re.search(
            r'공\s*급\s*자(.*?)(?=공\s*급\s*받\s*는\s*자|품\s*목|$)',
            self.raw_text,
            re.DOTALL | re.IGNORECASE
        )

        return match.group(1) if match else None

    def _find_buyer_section(self) -> Optional[str]:
        """공급받는자 섹션 텍스트 추출"""
        if not self.raw_text:
            return None

        # 공급받는자 ~ 품목 사이 텍스트 추출
        match = re.search(
            r'공\s*급\s*받\s*는\s*자(.*?)(?=품\s*목|$)',
            self.raw_text,
            re.DOTALL | re.IGNORECASE
        )

        return match.group(1) if match else None

    def _extract_items(self) -> List[Item]:
        """품목 정보 추출"""
        items = []

        # 품목 테이블 패턴
        # 번호 | 품목명 | 규격 | 수량 | 단위 | 단가 | 공급가액
        item_patterns = [
            r'(\d+)\s+([^\s]+)\s+([^\s]+)\s+(\d+)\s+([^\s]+)\s+([0-9,]+)\s+([0-9,]+)',
            r'(\d+)\s+([^\n]+?)\s+([^\n]+?)\s+(\d+(?:\.\d+)?)\s+([^\s]+)\s+([0-9,]+)\s+([0-9,]+)',
        ]

        for pattern in item_patterns:
            matches = self._find_all_patterns(pattern)
            if matches:
                for match in matches:
                    try:
                        item = Item(
                            item_number=int(match[0]),
                            item_name=self._clean_text(match[1]),
                            specification=self._clean_text(match[2]),
                            quantity=float(match[3].replace(',', '')),
                            unit=self._clean_text(match[4]),
                            unit_price=int(match[5].replace(',', '')),
                            supply_amount=int(match[6].replace(',', ''))
                        )
                        items.append(item)
                    except (ValueError, IndexError):
                        continue
                break

        return items

    def _extract_note(self) -> Optional[str]:
        """비고 추출"""
        pattern = r'비\s*고\s*[:\s]*([^\n]+)'
        result = self._find_pattern(pattern)
        if result:
            return self._clean_text(result)

        return None

    def _extract_payment_terms(self) -> Optional[str]:
        """지불 조건 추출"""
        patterns = [
            r'지불\s*조건\s*[:\s]*([^\n]+)',
            r'결제\s*조건\s*[:\s]*([^\n]+)',
            r'지불\s*방법\s*[:\s]*([^\n]+)',
        ]

        for pattern in patterns:
            result = self._find_pattern(pattern)
            if result:
                return self._clean_text(result)

        return None

    def _extract_delivery_terms(self) -> Optional[str]:
        """납품 조건 추출"""
        patterns = [
            r'납품\s*조건\s*[:\s]*([^\n]+)',
            r'납기\s*[:\s]*([^\n]+)',
            r'인도\s*조건\s*[:\s]*([^\n]+)',
        ]

        for pattern in patterns:
            result = self._find_pattern(pattern)
            if result:
                return self._clean_text(result)

        return None
