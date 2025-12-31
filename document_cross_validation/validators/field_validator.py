#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 필드 검증기
개별 필드의 유효성을 검증합니다.
"""

import re
from typing import Optional, List
from ..models.document_models import (
    ValidationError,
    ValidationLevel,
    DocumentType,
    CompanyInfo
)


class FieldValidator:
    """필드 검증기"""

    @staticmethod
    def validate_registration_number(reg_num: Optional[str],
                                     doc_type: DocumentType) -> Optional[ValidationError]:
        """
        사업자등록번호 유효성 검증

        Args:
            reg_num: 사업자등록번호
            doc_type: 문서 타입

        Returns:
            ValidationError 또는 None (정상)
        """
        if not reg_num:
            return ValidationError(
                level=ValidationLevel.ERROR,
                field_name="사업자등록번호",
                message="사업자등록번호가 누락되었습니다",
                document_types=[doc_type]
            )

        # 형식 검증 (000-00-00000)
        pattern = r'^\d{3}-\d{2}-\d{5}$'
        if not re.match(pattern, reg_num):
            return ValidationError(
                level=ValidationLevel.ERROR,
                field_name="사업자등록번호",
                message="사업자등록번호 형식이 올바르지 않습니다",
                actual_value=reg_num,
                expected_value="000-00-00000 형식",
                document_types=[doc_type]
            )

        # 체크섬 검증
        if not FieldValidator._validate_registration_checksum(reg_num):
            return ValidationError(
                level=ValidationLevel.WARNING,
                field_name="사업자등록번호",
                message="사업자등록번호 체크섬이 올바르지 않습니다",
                actual_value=reg_num,
                document_types=[doc_type]
            )

        return None

    @staticmethod
    def _validate_registration_checksum(reg_num: str) -> bool:
        """
        사업자등록번호 체크섬 검증

        Args:
            reg_num: 사업자등록번호 (000-00-00000 형식)

        Returns:
            유효 여부
        """
        # 하이픈 제거
        digits = reg_num.replace('-', '')

        if len(digits) != 10:
            return False

        # 체크섬 계산
        multipliers = [1, 3, 7, 1, 3, 7, 1, 3, 5]
        total = sum(int(d) * m for d, m in zip(digits[:9], multipliers))

        # 마지막 자리 검증
        check_digit = (10 - (total % 10)) % 10
        return int(digits[9]) == check_digit

    @staticmethod
    def validate_phone_number(phone: Optional[str],
                              doc_type: DocumentType) -> Optional[ValidationError]:
        """
        전화번호 유효성 검증

        Args:
            phone: 전화번호
            doc_type: 문서 타입

        Returns:
            ValidationError 또는 None (정상)
        """
        if not phone:
            return ValidationError(
                level=ValidationLevel.WARNING,
                field_name="연락처",
                message="연락처가 누락되었습니다",
                document_types=[doc_type]
            )

        # 형식 검증 (02-000-0000, 010-0000-0000 등)
        patterns = [
            r'^\d{2,3}-\d{3,4}-\d{4}$',
            r'^\d{10,11}$'
        ]

        is_valid = any(re.match(pattern, phone) for pattern in patterns)

        if not is_valid:
            return ValidationError(
                level=ValidationLevel.WARNING,
                field_name="연락처",
                message="연락처 형식이 올바르지 않습니다",
                actual_value=phone,
                document_types=[doc_type]
            )

        return None

    @staticmethod
    def validate_amount(amount: Optional[int],
                       field_name: str,
                       doc_type: DocumentType,
                       min_value: int = 0) -> Optional[ValidationError]:
        """
        금액 유효성 검증

        Args:
            amount: 금액
            field_name: 필드명
            doc_type: 문서 타입
            min_value: 최소값

        Returns:
            ValidationError 또는 None (정상)
        """
        if amount is None:
            return ValidationError(
                level=ValidationLevel.ERROR,
                field_name=field_name,
                message=f"{field_name}이(가) 누락되었습니다",
                document_types=[doc_type]
            )

        if amount < min_value:
            return ValidationError(
                level=ValidationLevel.ERROR,
                field_name=field_name,
                message=f"{field_name}이(가) {min_value}원 이상이어야 합니다",
                actual_value=f"{amount:,}원",
                expected_value=f"{min_value:,}원 이상",
                document_types=[doc_type]
            )

        return None

    @staticmethod
    def validate_company_info(company: CompanyInfo,
                             company_role: str,
                             doc_type: DocumentType) -> List[ValidationError]:
        """
        회사 정보 유효성 검증

        Args:
            company: 회사 정보
            company_role: 회사 역할 (공급자/공급받는자)
            doc_type: 문서 타입

        Returns:
            ValidationError 리스트
        """
        errors = []

        # 사업자등록번호 검증
        error = FieldValidator.validate_registration_number(
            company.registration_number, doc_type
        )
        if error:
            error.message = f"{company_role} {error.message}"
            errors.append(error)

        # 상호 검증
        if not company.company_name:
            errors.append(ValidationError(
                level=ValidationLevel.ERROR,
                field_name=f"{company_role} 상호",
                message=f"{company_role} 상호가 누락되었습니다",
                document_types=[doc_type]
            ))

        # 주소 검증
        if not company.address:
            errors.append(ValidationError(
                level=ValidationLevel.WARNING,
                field_name=f"{company_role} 주소",
                message=f"{company_role} 주소가 누락되었습니다",
                document_types=[doc_type]
            ))

        # 연락처 검증
        error = FieldValidator.validate_phone_number(company.phone, doc_type)
        if error:
            error.field_name = f"{company_role} 연락처"
            error.message = f"{company_role} {error.message}"
            errors.append(error)

        return errors

    @staticmethod
    def validate_date_format(date_str: Optional[str],
                            field_name: str,
                            doc_type: DocumentType) -> Optional[ValidationError]:
        """
        날짜 형식 검증

        Args:
            date_str: 날짜 문자열
            field_name: 필드명
            doc_type: 문서 타입

        Returns:
            ValidationError 또는 None (정상)
        """
        if not date_str:
            return ValidationError(
                level=ValidationLevel.WARNING,
                field_name=field_name,
                message=f"{field_name}이(가) 누락되었습니다",
                document_types=[doc_type]
            )

        # 날짜 형식 패턴
        patterns = [
            r'^\d{4}[-./]\d{1,2}[-./]\d{1,2}$',
            r'^\d{4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일$'
        ]

        is_valid = any(re.match(pattern, date_str) for pattern in patterns)

        if not is_valid:
            return ValidationError(
                level=ValidationLevel.WARNING,
                field_name=field_name,
                message=f"{field_name} 형식이 올바르지 않습니다",
                actual_value=date_str,
                document_types=[doc_type]
            )

        return None

    @staticmethod
    def validate_email(email: Optional[str],
                      doc_type: DocumentType) -> Optional[ValidationError]:
        """
        이메일 형식 검증

        Args:
            email: 이메일 주소
            doc_type: 문서 타입

        Returns:
            ValidationError 또는 None (정상)
        """
        if not email:
            return None  # 이메일은 선택 사항

        pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'

        if not re.match(pattern, email):
            return ValidationError(
                level=ValidationLevel.WARNING,
                field_name="이메일",
                message="이메일 형식이 올바르지 않습니다",
                actual_value=email,
                document_types=[doc_type]
            )

        return None
