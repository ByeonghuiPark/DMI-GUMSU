#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 메인 시스템
"""

from typing import Optional, Dict
from pathlib import Path

from .models.document_models import (
    BusinessRegistration,
    Quote,
    TransactionStatement,
    InspectionCertificate,
    ValidationResult
)
from .parsers import (
    BusinessRegistrationParser,
    QuoteParser,
    TransactionStatementParser,
    InspectionCertificateParser
)
from .validators import CrossValidator
from .reports import ValidationReportGenerator


class DocumentCrossValidator:
    """문서 교차 검증 시스템"""

    def __init__(self, use_ocr: bool = True, tesseract_path: Optional[str] = None):
        """
        초기화

        Args:
            use_ocr: OCR 사용 여부 (이미지 PDF 처리)
            tesseract_path: Tesseract 실행 파일 경로 (선택사항)
        """
        self.business_reg_parser = BusinessRegistrationParser(
            use_ocr=use_ocr, tesseract_path=tesseract_path
        )
        self.quote_parser = QuoteParser(
            use_ocr=use_ocr, tesseract_path=tesseract_path
        )
        self.transaction_parser = TransactionStatementParser(
            use_ocr=use_ocr, tesseract_path=tesseract_path
        )
        self.inspection_parser = InspectionCertificateParser(
            use_ocr=use_ocr, tesseract_path=tesseract_path
        )
        self.validator = CrossValidator()
        self.report_generator = ValidationReportGenerator()

        # 파싱된 문서
        self.business_registration: Optional[BusinessRegistration] = None
        self.quote: Optional[Quote] = None
        self.transaction: Optional[TransactionStatement] = None
        self.inspection: Optional[InspectionCertificate] = None

    def load_business_registration(self, file_path: str) -> BusinessRegistration:
        """
        사업자등록증 로드

        Args:
            file_path: PDF 파일 경로

        Returns:
            BusinessRegistration 객체
        """
        self.business_registration = self.business_reg_parser.parse(file_path)
        return self.business_registration

    def load_quote(self, file_path: str) -> Quote:
        """
        견적서 로드

        Args:
            file_path: PDF 파일 경로

        Returns:
            Quote 객체
        """
        self.quote = self.quote_parser.parse(file_path)
        return self.quote

    def load_transaction_statement(self, file_path: str) -> TransactionStatement:
        """
        거래명세서 로드

        Args:
            file_path: PDF 파일 경로

        Returns:
            TransactionStatement 객체
        """
        self.transaction = self.transaction_parser.parse(file_path)
        return self.transaction

    def load_inspection_certificate(self, file_path: str) -> InspectionCertificate:
        """
        검수서 로드

        Args:
            file_path: PDF 파일 경로

        Returns:
            InspectionCertificate 객체
        """
        self.inspection = self.inspection_parser.parse(file_path)
        return self.inspection

    def load_documents(self, document_paths: Dict[str, str]):
        """
        여러 문서 한 번에 로드

        Args:
            document_paths: 문서 타입별 파일 경로
                {
                    'business_registration': 'path/to/file.pdf',
                    'quote': 'path/to/file.pdf',
                    'transaction': 'path/to/file.pdf',
                    'inspection': 'path/to/file.pdf'
                }
        """
        if 'business_registration' in document_paths:
            self.load_business_registration(document_paths['business_registration'])

        if 'quote' in document_paths:
            self.load_quote(document_paths['quote'])

        if 'transaction' in document_paths:
            self.load_transaction_statement(document_paths['transaction'])

        if 'inspection' in document_paths:
            self.load_inspection_certificate(document_paths['inspection'])

    def validate(self) -> ValidationResult:
        """
        문서 교차 검증 실행

        Returns:
            ValidationResult
        """
        return self.validator.validate_all(
            business_reg=self.business_registration,
            quote=self.quote,
            transaction=self.transaction,
            inspection=self.inspection
        )

    def validate_and_report(self, output_path: Optional[str] = None,
                           report_format: str = "text") -> ValidationResult:
        """
        검증 실행 및 리포트 생성

        Args:
            output_path: 리포트 출력 경로 (None이면 콘솔 출력)
            report_format: 리포트 형식 (text, html, json)

        Returns:
            ValidationResult
        """
        # 검증 실행
        result = self.validate()

        # 리포트 생성
        if output_path:
            self.report_generator.save_report(result, output_path, report_format)
        else:
            # 콘솔 출력
            if report_format == "text":
                print(self.report_generator.generate_text_report(result))
            elif report_format == "json":
                print(self.report_generator.generate_json_report(result))
            elif report_format == "html":
                print(self.report_generator.generate_html_report(result))

        return result

    def get_summary(self) -> str:
        """
        로드된 문서 요약 정보

        Returns:
            요약 문자열
        """
        lines = []
        lines.append("=" * 60)
        lines.append("로드된 문서 정보".center(60))
        lines.append("=" * 60)

        if self.business_registration:
            lines.append("\n[사업자등록증]")
            lines.append(f"  상호: {self.business_registration.company_name}")
            lines.append(f"  등록번호: {self.business_registration.registration_number}")
            lines.append(f"  주소: {self.business_registration.address}")

        if self.quote:
            lines.append("\n[견적서]")
            lines.append(f"  견적서 번호: {self.quote.quote_number}")
            lines.append(f"  공급자: {self.quote.supplier.company_name}")
            lines.append(f"  공급받는자: {self.quote.buyer.company_name}")
            lines.append(f"  총 금액: {self.quote.total_amount:,}원" if self.quote.total_amount else "  총 금액: -")

        if self.transaction:
            lines.append("\n[거래명세서]")
            lines.append(f"  명세서 번호: {self.transaction.statement_number}")
            lines.append(f"  공급자: {self.transaction.supplier.company_name}")
            lines.append(f"  공급받는자: {self.transaction.buyer.company_name}")
            lines.append(f"  총 금액: {self.transaction.total_amount:,}원" if self.transaction.total_amount else "  총 금액: -")

        if self.inspection:
            lines.append("\n[검수서]")
            lines.append(f"  검수서 번호: {self.inspection.certificate_number}")
            lines.append(f"  공급자: {self.inspection.supplier.company_name}")
            lines.append(f"  공급받는자: {self.inspection.buyer.company_name}")
            lines.append(f"  검수 결과: {self.inspection.inspection_result}")
            lines.append(f"  총 금액: {self.inspection.total_amount:,}원" if self.inspection.total_amount else "  총 금액: -")

        lines.append("\n" + "=" * 60)

        return "\n".join(lines)

    def reset(self):
        """모든 로드된 문서 초기화"""
        self.business_registration = None
        self.quote = None
        self.transaction = None
        self.inspection = None
