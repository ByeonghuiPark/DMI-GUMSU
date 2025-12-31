#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 데이터 모델
사업자등록증, 견적서, 거래명세서, 검수서의 데이터 모델을 정의합니다.
"""

from dataclasses import dataclass, field
from typing import List, Optional, Dict, Any
from datetime import datetime
from enum import Enum


class DocumentType(Enum):
    """문서 타입"""
    BUSINESS_REGISTRATION = "사업자등록증"
    QUOTE = "견적서"
    TRANSACTION_STATEMENT = "거래명세서"
    INSPECTION_CERTIFICATE = "검수서"


class ValidationLevel(Enum):
    """검증 레벨"""
    INFO = "정보"
    WARNING = "경고"
    ERROR = "오류"
    CRITICAL = "치명적"


@dataclass
class CompanyInfo:
    """회사 정보"""
    registration_number: Optional[str] = None  # 사업자등록번호 (000-00-00000)
    company_name: Optional[str] = None         # 상호/법인명
    ceo_name: Optional[str] = None             # 대표자명
    address: Optional[str] = None              # 사업장 주소
    phone: Optional[str] = None                # 연락처
    email: Optional[str] = None                # 이메일
    business_type: Optional[str] = None        # 업태
    business_item: Optional[str] = None        # 종목

    def __post_init__(self):
        """데이터 정규화"""
        if self.registration_number:
            self.registration_number = self._normalize_registration_number(
                self.registration_number
            )
        if self.phone:
            self.phone = self._normalize_phone(self.phone)

    @staticmethod
    def _normalize_registration_number(reg_num: str) -> str:
        """사업자등록번호 정규화 (000-00-00000 형식)"""
        digits = ''.join(filter(str.isdigit, reg_num))
        if len(digits) == 10:
            return f"{digits[:3]}-{digits[3:5]}-{digits[5:]}"
        return reg_num

    @staticmethod
    def _normalize_phone(phone: str) -> str:
        """전화번호 정규화"""
        # 숫자만 추출
        digits = ''.join(filter(str.isdigit, phone))
        # 형식에 맞게 변환
        if len(digits) == 10:
            return f"{digits[:3]}-{digits[3:6]}-{digits[6:]}"
        elif len(digits) == 11:
            return f"{digits[:3]}-{digits[3:7]}-{digits[7:]}"
        elif len(digits) == 9:
            return f"{digits[:2]}-{digits[2:5]}-{digits[5:]}"
        return phone


@dataclass
class Item:
    """품목 정보"""
    item_number: Optional[int] = None          # 품목 번호
    item_name: Optional[str] = None            # 품목명
    specification: Optional[str] = None        # 규격
    quantity: Optional[float] = None           # 수량
    unit: Optional[str] = None                 # 단위
    unit_price: Optional[int] = None           # 단가
    supply_amount: Optional[int] = None        # 공급가액
    tax_amount: Optional[int] = None           # 세액
    total_amount: Optional[int] = None         # 합계금액
    note: Optional[str] = None                 # 비고


@dataclass
class BusinessRegistration:
    """사업자등록증"""
    document_type: DocumentType = DocumentType.BUSINESS_REGISTRATION
    file_path: Optional[str] = None

    # 사업자 정보
    registration_number: Optional[str] = None
    company_name: Optional[str] = None
    ceo_name: Optional[str] = None
    opening_date: Optional[str] = None         # 개업 연월일

    # 사업장 정보
    address: Optional[str] = None
    business_location: Optional[str] = None    # 사업장 소재지

    # 업종 정보
    business_type: Optional[str] = None        # 업태
    business_item: Optional[str] = None        # 종목

    # 연락처
    phone: Optional[str] = None

    # 메타 정보
    extracted_at: datetime = field(default_factory=datetime.now)
    raw_text: Optional[str] = None

    def to_company_info(self) -> CompanyInfo:
        """CompanyInfo 객체로 변환"""
        return CompanyInfo(
            registration_number=self.registration_number,
            company_name=self.company_name,
            ceo_name=self.ceo_name,
            address=self.address or self.business_location,
            phone=self.phone,
            business_type=self.business_type,
            business_item=self.business_item
        )


@dataclass
class Quote:
    """견적서"""
    document_type: DocumentType = DocumentType.QUOTE
    file_path: Optional[str] = None

    # 문서 정보
    quote_number: Optional[str] = None         # 견적서 번호
    quote_date: Optional[str] = None           # 견적일
    valid_until: Optional[str] = None          # 유효기간

    # 공급자 정보
    supplier: CompanyInfo = field(default_factory=CompanyInfo)

    # 공급받는자 정보
    buyer: CompanyInfo = field(default_factory=CompanyInfo)

    # 품목 정보
    items: List[Item] = field(default_factory=list)

    # 금액 정보
    total_supply_amount: Optional[int] = None  # 공급가액 합계
    total_tax_amount: Optional[int] = None     # 세액 합계
    total_amount: Optional[int] = None         # 총 합계

    # 기타
    note: Optional[str] = None                 # 비고
    payment_terms: Optional[str] = None        # 지불 조건
    delivery_terms: Optional[str] = None       # 납품 조건

    # 메타 정보
    extracted_at: datetime = field(default_factory=datetime.now)
    raw_text: Optional[str] = None


@dataclass
class TransactionStatement:
    """거래명세서"""
    document_type: DocumentType = DocumentType.TRANSACTION_STATEMENT
    file_path: Optional[str] = None

    # 문서 정보
    statement_number: Optional[str] = None     # 명세서 번호
    statement_date: Optional[str] = None       # 작성일
    transaction_date: Optional[str] = None     # 거래일

    # 공급자 정보
    supplier: CompanyInfo = field(default_factory=CompanyInfo)

    # 공급받는자 정보
    buyer: CompanyInfo = field(default_factory=CompanyInfo)

    # 품목 정보
    items: List[Item] = field(default_factory=list)

    # 금액 정보
    total_supply_amount: Optional[int] = None
    total_tax_amount: Optional[int] = None
    total_amount: Optional[int] = None

    # 기타
    note: Optional[str] = None

    # 메타 정보
    extracted_at: datetime = field(default_factory=datetime.now)
    raw_text: Optional[str] = None


@dataclass
class InspectionCertificate:
    """검수서"""
    document_type: DocumentType = DocumentType.INSPECTION_CERTIFICATE
    file_path: Optional[str] = None

    # 문서 정보
    certificate_number: Optional[str] = None   # 검수서 번호
    inspection_date: Optional[str] = None      # 검수일

    # 공급자 정보
    supplier: CompanyInfo = field(default_factory=CompanyInfo)

    # 공급받는자 정보
    buyer: CompanyInfo = field(default_factory=CompanyInfo)

    # 검수자 정보
    inspector_name: Optional[str] = None       # 검수자명
    inspector_department: Optional[str] = None # 검수자 부서

    # 품목 정보
    items: List[Item] = field(default_factory=list)

    # 금액 정보
    total_supply_amount: Optional[int] = None
    total_tax_amount: Optional[int] = None
    total_amount: Optional[int] = None

    # 검수 결과
    inspection_result: Optional[str] = None    # 검수 결과 (합격/불합격)
    inspection_note: Optional[str] = None      # 검수 의견

    # 기타
    note: Optional[str] = None

    # 메타 정보
    extracted_at: datetime = field(default_factory=datetime.now)
    raw_text: Optional[str] = None


@dataclass
class ValidationError:
    """검증 오류"""
    level: ValidationLevel                     # 오류 레벨
    field_name: str                            # 필드명
    message: str                               # 오류 메시지
    expected_value: Optional[Any] = None       # 예상 값
    actual_value: Optional[Any] = None         # 실제 값
    document_types: List[DocumentType] = field(default_factory=list)  # 관련 문서

    def __str__(self) -> str:
        docs = ", ".join([dt.value for dt in self.document_types])
        msg = f"[{self.level.value}] {self.field_name}: {self.message}"
        if self.expected_value and self.actual_value:
            msg += f" (예상: {self.expected_value}, 실제: {self.actual_value})"
        if docs:
            msg += f" - 관련 문서: {docs}"
        return msg


@dataclass
class ValidationResult:
    """검증 결과"""
    is_valid: bool                             # 전체 검증 성공 여부
    errors: List[ValidationError] = field(default_factory=list)
    warnings: List[ValidationError] = field(default_factory=list)
    info: List[ValidationError] = field(default_factory=list)

    # 검증 통계
    total_checks: int = 0                      # 총 검증 항목 수
    passed_checks: int = 0                     # 통과한 검증 수
    failed_checks: int = 0                     # 실패한 검증 수

    # 검증 시간
    validation_started_at: Optional[datetime] = None
    validation_completed_at: Optional[datetime] = None

    def add_error(self, error: ValidationError):
        """오류 추가"""
        if error.level == ValidationLevel.CRITICAL or error.level == ValidationLevel.ERROR:
            self.errors.append(error)
            self.failed_checks += 1
            self.is_valid = False
        elif error.level == ValidationLevel.WARNING:
            self.warnings.append(error)
        else:
            self.info.append(error)
        self.total_checks += 1

    def add_success(self):
        """성공한 검증 추가"""
        self.passed_checks += 1
        self.total_checks += 1

    @property
    def error_count(self) -> int:
        """오류 개수"""
        return len(self.errors)

    @property
    def warning_count(self) -> int:
        """경고 개수"""
        return len(self.warnings)

    @property
    def success_rate(self) -> float:
        """성공률"""
        if self.total_checks == 0:
            return 0.0
        return (self.passed_checks / self.total_checks) * 100

    def get_summary(self) -> str:
        """검증 결과 요약"""
        return (
            f"검증 결과: {'성공' if self.is_valid else '실패'}\n"
            f"총 검증 항목: {self.total_checks}개\n"
            f"통과: {self.passed_checks}개 ({self.success_rate:.1f}%)\n"
            f"실패: {self.failed_checks}개\n"
            f"오류: {self.error_count}개\n"
            f"경고: {self.warning_count}개"
        )
