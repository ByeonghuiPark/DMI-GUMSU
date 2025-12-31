#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 사용 예제
"""

from document_cross_validation import DocumentCrossValidator


def example_1_basic_validation():
    """예제 1: 기본 검증"""
    print("=" * 60)
    print("예제 1: 기본 검증")
    print("=" * 60)

    # 검증기 초기화
    validator = DocumentCrossValidator()

    # 문서 로드 (실제 파일 경로로 변경 필요)
    try:
        validator.load_quote('samples/견적서.pdf')
        validator.load_transaction_statement('samples/거래명세서.pdf')

        # 검증 실행
        result = validator.validate()

        # 결과 출력
        print(result.get_summary())

        if result.is_valid:
            print("\n✓ 검증 성공!")
        else:
            print(f"\n✗ 검증 실패")
            print(f"\n오류 목록:")
            for error in result.errors:
                print(f"- {error}")

    except FileNotFoundError:
        print("샘플 파일을 찾을 수 없습니다. 실제 파일 경로를 지정하세요.")


def example_2_with_report():
    """예제 2: HTML 리포트 생성"""
    print("\n" + "=" * 60)
    print("예제 2: HTML 리포트 생성")
    print("=" * 60)

    validator = DocumentCrossValidator()

    try:
        # 여러 문서 한 번에 로드
        validator.load_documents({
            'quote': 'samples/견적서.pdf',
            'transaction': 'samples/거래명세서.pdf',
            'inspection': 'samples/검수서.pdf'
        })

        # 검증 및 HTML 리포트 생성
        result = validator.validate_and_report(
            output_path='validation_report.html',
            report_format='html'
        )

        print(f"검증 완료: {result.is_valid}")
        print(f"리포트 저장됨: validation_report.html")

    except FileNotFoundError:
        print("샘플 파일을 찾을 수 없습니다.")


def example_3_manual_data():
    """예제 3: 수동으로 데이터 생성 및 검증"""
    print("\n" + "=" * 60)
    print("예제 3: 수동 데이터 검증")
    print("=" * 60)

    from document_cross_validation.models.document_models import (
        Quote,
        TransactionStatement,
        CompanyInfo
    )
    from document_cross_validation.validators import CrossValidator

    # 견적서 데이터 생성
    quote = Quote()
    quote.supplier = CompanyInfo(
        registration_number="214-81-12345",
        company_name="공급자 주식회사",
        address="서울특별시 강남구 테헤란로 123",
        phone="02-1234-5678"
    )
    quote.buyer = CompanyInfo(
        registration_number="123-45-67890",
        company_name="공급받는자 주식회사"
    )
    quote.total_amount = 1000000

    # 거래명세서 데이터 생성
    transaction = TransactionStatement()
    transaction.supplier = CompanyInfo(
        registration_number="214-81-12345",  # 일치
        company_name="공급자 주식회사",
        address="서울특별시 강남구 테헤란로 123",
        phone="02-1234-5678"
    )
    transaction.buyer = CompanyInfo(
        registration_number="123-45-67890",
        company_name="공급받는자 주식회사"
    )
    transaction.total_amount = 1000000  # 일치

    # 검증
    validator = CrossValidator()
    result = validator.validate_all(quote=quote, transaction=transaction)

    print(result.get_summary())


def example_4_field_validation():
    """예제 4: 개별 필드 검증"""
    print("\n" + "=" * 60)
    print("예제 4: 개별 필드 검증")
    print("=" * 60)

    from document_cross_validation.validators import FieldValidator
    from document_cross_validation.models.document_models import (
        DocumentType,
        CompanyInfo
    )

    # 사업자등록번호 검증
    reg_num = "214-81-12345"
    error = FieldValidator.validate_registration_number(
        reg_num, DocumentType.BUSINESS_REGISTRATION
    )

    if error:
        print(f"사업자등록번호 검증 실패: {error}")
    else:
        print(f"사업자등록번호 검증 성공: {reg_num}")

    # 전화번호 검증
    phone = "02-1234-5678"
    error = FieldValidator.validate_phone_number(phone, DocumentType.QUOTE)

    if error:
        print(f"전화번호 검증 실패: {error}")
    else:
        print(f"전화번호 검증 성공: {phone}")

    # 회사 정보 검증
    company = CompanyInfo(
        registration_number="214-81-12345",
        company_name="테스트 주식회사",
        address="서울특별시 강남구",
        phone="02-1234-5678"
    )

    errors = FieldValidator.validate_company_info(
        company, "공급자", DocumentType.QUOTE
    )

    if errors:
        print(f"\n회사 정보 검증 오류:")
        for error in errors:
            print(f"- {error}")
    else:
        print("\n회사 정보 검증 성공")


if __name__ == '__main__':
    # 예제 실행
    example_1_basic_validation()
    # example_2_with_report()
    example_3_manual_data()
    example_4_field_validation()

    print("\n" + "=" * 60)
    print("모든 예제 완료")
    print("=" * 60)
