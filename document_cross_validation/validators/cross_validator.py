#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 교차 검증 엔진
여러 문서 간의 데이터 일치성을 검증합니다.
"""

from typing import Optional, List, Dict, Any
from datetime import datetime
from ..models.document_models import (
    BusinessRegistration,
    Quote,
    TransactionStatement,
    InspectionCertificate,
    ValidationResult,
    ValidationError,
    ValidationLevel,
    DocumentType,
    CompanyInfo
)
from .field_validator import FieldValidator


class CrossValidator:
    """교차 검증 엔진"""

    def __init__(self):
        self.field_validator = FieldValidator()

    def validate_all(self,
                    business_reg: Optional[BusinessRegistration] = None,
                    quote: Optional[Quote] = None,
                    transaction: Optional[TransactionStatement] = None,
                    inspection: Optional[InspectionCertificate] = None) -> ValidationResult:
        """
        전체 문서 교차 검증

        Args:
            business_reg: 사업자등록증
            quote: 견적서
            transaction: 거래명세서
            inspection: 검수서

        Returns:
            ValidationResult
        """
        result = ValidationResult(
            is_valid=True,
            validation_started_at=datetime.now()
        )

        # 제공된 문서 확인
        documents = {
            'business_reg': business_reg,
            'quote': quote,
            'transaction': transaction,
            'inspection': inspection
        }

        provided_docs = {k: v for k, v in documents.items() if v is not None}

        if not provided_docs:
            result.add_error(ValidationError(
                level=ValidationLevel.CRITICAL,
                field_name="문서",
                message="검증할 문서가 제공되지 않았습니다"
            ))
            result.validation_completed_at = datetime.now()
            return result

        # 1. 개별 문서 필드 검증
        for doc_name, doc in provided_docs.items():
            self._validate_document_fields(doc, result)

        # 2. 사업자등록번호 교차 검증
        self._validate_registration_numbers(provided_docs, result)

        # 3. 회사 정보 교차 검증
        self._validate_company_info_cross(provided_docs, result)

        # 4. 금액 교차 검증
        self._validate_amounts_cross(provided_docs, result)

        # 5. 품목 교차 검증
        self._validate_items_cross(provided_docs, result)

        result.validation_completed_at = datetime.now()
        return result

    def _validate_document_fields(self, doc: Any, result: ValidationResult):
        """개별 문서의 필드 검증"""

        if isinstance(doc, BusinessRegistration):
            self._validate_business_registration(doc, result)
        elif isinstance(doc, Quote):
            self._validate_quote(doc, result)
        elif isinstance(doc, TransactionStatement):
            self._validate_transaction_statement(doc, result)
        elif isinstance(doc, InspectionCertificate):
            self._validate_inspection_certificate(doc, result)

    def _validate_business_registration(self, doc: BusinessRegistration,
                                       result: ValidationResult):
        """사업자등록증 필드 검증"""
        # 사업자등록번호
        error = self.field_validator.validate_registration_number(
            doc.registration_number, DocumentType.BUSINESS_REGISTRATION
        )
        if error:
            result.add_error(error)
        else:
            result.add_success()

        # 상호
        if not doc.company_name:
            result.add_error(ValidationError(
                level=ValidationLevel.ERROR,
                field_name="상호",
                message="상호가 누락되었습니다",
                document_types=[DocumentType.BUSINESS_REGISTRATION]
            ))
        else:
            result.add_success()

        # 주소
        if not doc.address and not doc.business_location:
            result.add_error(ValidationError(
                level=ValidationLevel.WARNING,
                field_name="주소",
                message="사업장 주소가 누락되었습니다",
                document_types=[DocumentType.BUSINESS_REGISTRATION]
            ))
        else:
            result.add_success()

    def _validate_quote(self, doc: Quote, result: ValidationResult):
        """견적서 필드 검증"""
        # 공급자 정보
        errors = self.field_validator.validate_company_info(
            doc.supplier, "공급자", DocumentType.QUOTE
        )
        for error in errors:
            result.add_error(error)
        if not errors:
            result.add_success()

        # 공급받는자 정보
        errors = self.field_validator.validate_company_info(
            doc.buyer, "공급받는자", DocumentType.QUOTE
        )
        for error in errors:
            result.add_error(error)
        if not errors:
            result.add_success()

        # 금액 정보
        if doc.total_amount is not None:
            error = self.field_validator.validate_amount(
                doc.total_amount, "총 합계 금액", DocumentType.QUOTE
            )
            if error:
                result.add_error(error)
            else:
                result.add_success()

    def _validate_transaction_statement(self, doc: TransactionStatement,
                                       result: ValidationResult):
        """거래명세서 필드 검증"""
        # 공급자 정보
        errors = self.field_validator.validate_company_info(
            doc.supplier, "공급자", DocumentType.TRANSACTION_STATEMENT
        )
        for error in errors:
            result.add_error(error)
        if not errors:
            result.add_success()

        # 공급받는자 정보
        errors = self.field_validator.validate_company_info(
            doc.buyer, "공급받는자", DocumentType.TRANSACTION_STATEMENT
        )
        for error in errors:
            result.add_error(error)
        if not errors:
            result.add_success()

        # 금액 정보
        if doc.total_amount is not None:
            error = self.field_validator.validate_amount(
                doc.total_amount, "총 합계 금액", DocumentType.TRANSACTION_STATEMENT
            )
            if error:
                result.add_error(error)
            else:
                result.add_success()

    def _validate_inspection_certificate(self, doc: InspectionCertificate,
                                        result: ValidationResult):
        """검수서 필드 검증"""
        # 공급자 정보
        errors = self.field_validator.validate_company_info(
            doc.supplier, "공급자", DocumentType.INSPECTION_CERTIFICATE
        )
        for error in errors:
            result.add_error(error)
        if not errors:
            result.add_success()

        # 공급받는자 정보
        errors = self.field_validator.validate_company_info(
            doc.buyer, "공급받는자", DocumentType.INSPECTION_CERTIFICATE
        )
        for error in errors:
            result.add_error(error)
        if not errors:
            result.add_success()

        # 검수 결과
        if doc.inspection_result:
            result.add_success()

    def _validate_registration_numbers(self, docs: Dict[str, Any],
                                      result: ValidationResult):
        """사업자등록번호 교차 검증"""

        # 사업자등록증의 번호를 기준으로 검증
        if 'business_reg' in docs:
            base_reg_num = docs['business_reg'].registration_number

            # 견적서 공급자
            if 'quote' in docs and docs['quote'].supplier.registration_number:
                self._compare_registration_numbers(
                    base_reg_num,
                    docs['quote'].supplier.registration_number,
                    "사업자등록증",
                    "견적서 공급자",
                    result
                )

            # 거래명세서 공급자
            if 'transaction' in docs and docs['transaction'].supplier.registration_number:
                self._compare_registration_numbers(
                    base_reg_num,
                    docs['transaction'].supplier.registration_number,
                    "사업자등록증",
                    "거래명세서 공급자",
                    result
                )

            # 검수서 공급자
            if 'inspection' in docs and docs['inspection'].supplier.registration_number:
                self._compare_registration_numbers(
                    base_reg_num,
                    docs['inspection'].supplier.registration_number,
                    "사업자등록증",
                    "검수서 공급자",
                    result
                )

        # 견적서 - 거래명세서 - 검수서 간 교차 검증
        # 공급자 사업자등록번호
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.supplier.registration_number,
            "공급자 사업자등록번호",
            result
        )

        # 공급받는자 사업자등록번호
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.buyer.registration_number,
            "공급받는자 사업자등록번호",
            result
        )

    def _compare_registration_numbers(self, reg1: Optional[str], reg2: Optional[str],
                                     source1: str, source2: str,
                                     result: ValidationResult):
        """두 사업자등록번호 비교"""
        if reg1 and reg2:
            if reg1 != reg2:
                result.add_error(ValidationError(
                    level=ValidationLevel.ERROR,
                    field_name="사업자등록번호",
                    message=f"{source1}과(와) {source2}의 사업자등록번호가 일치하지 않습니다",
                    expected_value=reg1,
                    actual_value=reg2
                ))
            else:
                result.add_success()

    def _validate_company_info_cross(self, docs: Dict[str, Any],
                                    result: ValidationResult):
        """회사 정보 교차 검증"""

        # 공급자 상호
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.supplier.company_name,
            "공급자 상호",
            result
        )

        # 공급받는자 상호
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.buyer.company_name,
            "공급받는자 상호",
            result
        )

        # 공급자 주소
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.supplier.address,
            "공급자 주소",
            result,
            level=ValidationLevel.WARNING
        )

        # 공급자 연락처
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.supplier.phone,
            "공급자 연락처",
            result,
            level=ValidationLevel.WARNING
        )

    def _validate_amounts_cross(self, docs: Dict[str, Any],
                               result: ValidationResult):
        """금액 교차 검증"""

        # 총 합계 금액
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.total_amount,
            "총 합계 금액",
            result,
            level=ValidationLevel.ERROR
        )

        # 공급가액
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.total_supply_amount,
            "공급가액 합계",
            result,
            level=ValidationLevel.ERROR
        )

        # 세액
        self._cross_validate_field(
            docs,
            ['quote', 'transaction', 'inspection'],
            lambda doc: doc.total_tax_amount,
            "세액 합계",
            result,
            level=ValidationLevel.WARNING
        )

    def _validate_items_cross(self, docs: Dict[str, Any],
                             result: ValidationResult):
        """품목 교차 검증"""

        doc_list = ['quote', 'transaction', 'inspection']
        available_docs = [docs[k] for k in doc_list if k in docs]

        if len(available_docs) < 2:
            return  # 비교할 문서가 2개 미만

        # 품목 개수 비교
        item_counts = [len(doc.items) for doc in available_docs]

        if len(set(item_counts)) > 1:
            result.add_error(ValidationError(
                level=ValidationLevel.WARNING,
                field_name="품목 개수",
                message="문서 간 품목 개수가 일치하지 않습니다",
                actual_value=f"견적서: {item_counts[0] if len(item_counts) > 0 else 0}, "
                           f"거래명세서: {item_counts[1] if len(item_counts) > 1 else 0}, "
                           f"검수서: {item_counts[2] if len(item_counts) > 2 else 0}"
            ))
        else:
            result.add_success()

    def _cross_validate_field(self, docs: Dict[str, Any],
                             doc_keys: List[str],
                             field_getter: callable,
                             field_name: str,
                             result: ValidationResult,
                             level: ValidationLevel = ValidationLevel.ERROR):
        """필드 교차 검증"""

        values = {}
        for key in doc_keys:
            if key in docs:
                value = field_getter(docs[key])
                if value is not None:
                    values[key] = value

        if len(values) < 2:
            return  # 비교할 값이 2개 미만

        # 모든 값이 동일한지 확인
        unique_values = set(values.values())

        if len(unique_values) > 1:
            result.add_error(ValidationError(
                level=level,
                field_name=field_name,
                message=f"{field_name}이(가) 문서 간 일치하지 않습니다",
                actual_value=", ".join([f"{k}: {v}" for k, v in values.items()])
            ))
        else:
            result.add_success()
