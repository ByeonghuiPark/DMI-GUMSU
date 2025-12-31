#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 검증기 테스트
"""

import unittest
from ..models.document_models import (
    CompanyInfo,
    Quote,
    TransactionStatement,
    DocumentType
)
from ..validators import FieldValidator, CrossValidator


class TestFieldValidator(unittest.TestCase):
    """필드 검증기 테스트"""

    def test_registration_number_valid(self):
        """유효한 사업자등록번호 검증"""
        # 214-81-12345 (체크섬 예시)
        error = FieldValidator.validate_registration_number(
            "214-81-12345", DocumentType.BUSINESS_REGISTRATION
        )
        # 체크섬이 정확하지 않으면 경고가 나올 수 있음
        self.assertIn(error is None or error.level.name, [None, 'WARNING'])

    def test_registration_number_invalid_format(self):
        """잘못된 형식의 사업자등록번호"""
        error = FieldValidator.validate_registration_number(
            "1234567890", DocumentType.BUSINESS_REGISTRATION
        )
        self.assertIsNotNone(error)
        self.assertEqual(error.level.name, 'ERROR')

    def test_registration_number_missing(self):
        """사업자등록번호 누락"""
        error = FieldValidator.validate_registration_number(
            None, DocumentType.BUSINESS_REGISTRATION
        )
        self.assertIsNotNone(error)
        self.assertEqual(error.level.name, 'ERROR')

    def test_phone_number_valid(self):
        """유효한 전화번호 검증"""
        error = FieldValidator.validate_phone_number(
            "02-1234-5678", DocumentType.QUOTE
        )
        self.assertIsNone(error)

    def test_phone_number_invalid(self):
        """잘못된 전화번호"""
        error = FieldValidator.validate_phone_number(
            "123", DocumentType.QUOTE
        )
        self.assertIsNotNone(error)
        self.assertEqual(error.level.name, 'WARNING')

    def test_amount_valid(self):
        """유효한 금액 검증"""
        error = FieldValidator.validate_amount(
            100000, "공급가액", DocumentType.QUOTE
        )
        self.assertIsNone(error)

    def test_amount_negative(self):
        """음수 금액"""
        error = FieldValidator.validate_amount(
            -1000, "공급가액", DocumentType.QUOTE, min_value=0
        )
        self.assertIsNotNone(error)
        self.assertEqual(error.level.name, 'ERROR')

    def test_company_info_validation(self):
        """회사 정보 검증"""
        company = CompanyInfo(
            registration_number="214-81-12345",
            company_name="테스트 주식회사",
            address="서울특별시 강남구",
            phone="02-1234-5678"
        )

        errors = FieldValidator.validate_company_info(
            company, "공급자", DocumentType.QUOTE
        )

        # 체크섬 경고를 제외하면 오류가 없어야 함
        critical_errors = [e for e in errors if e.level.name == 'ERROR']
        self.assertEqual(len(critical_errors), 0)


class TestCrossValidator(unittest.TestCase):
    """교차 검증기 테스트"""

    def setUp(self):
        """테스트 설정"""
        self.validator = CrossValidator()

        # 테스트용 견적서
        self.quote = Quote()
        self.quote.supplier = CompanyInfo(
            registration_number="214-81-12345",
            company_name="공급자 주식회사",
            address="서울특별시 강남구",
            phone="02-1234-5678"
        )
        self.quote.buyer = CompanyInfo(
            registration_number="123-45-67890",
            company_name="공급받는자 주식회사"
        )
        self.quote.total_amount = 1000000

        # 테스트용 거래명세서
        self.transaction = TransactionStatement()
        self.transaction.supplier = CompanyInfo(
            registration_number="214-81-12345",
            company_name="공급자 주식회사",
            address="서울특별시 강남구",
            phone="02-1234-5678"
        )
        self.transaction.buyer = CompanyInfo(
            registration_number="123-45-67890",
            company_name="공급받는자 주식회사"
        )
        self.transaction.total_amount = 1000000

    def test_matching_documents(self):
        """일치하는 문서 검증"""
        result = self.validator.validate_all(
            quote=self.quote,
            transaction=self.transaction
        )

        # 체크섬 경고를 제외하면 오류가 없어야 함
        critical_errors = [e for e in result.errors if e.level.name == 'ERROR']
        self.assertEqual(len(critical_errors), 0)

    def test_mismatched_amounts(self):
        """금액 불일치 검증"""
        self.transaction.total_amount = 2000000

        result = self.validator.validate_all(
            quote=self.quote,
            transaction=self.transaction
        )

        # 금액 불일치 오류가 있어야 함
        amount_errors = [e for e in result.errors if "금액" in e.field_name]
        self.assertGreater(len(amount_errors), 0)

    def test_mismatched_registration_numbers(self):
        """사업자등록번호 불일치 검증"""
        self.transaction.supplier.registration_number = "999-99-99999"

        result = self.validator.validate_all(
            quote=self.quote,
            transaction=self.transaction
        )

        # 사업자등록번호 불일치 오류가 있어야 함
        reg_errors = [e for e in result.errors if "사업자등록번호" in e.field_name]
        self.assertGreater(len(reg_errors), 0)


if __name__ == '__main__':
    unittest.main()
