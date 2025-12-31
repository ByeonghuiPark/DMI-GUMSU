#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - CLI 인터페이스
"""

import argparse
import sys
from pathlib import Path

from ..document_cross_validator import DocumentCrossValidator


def main():
    """CLI 메인 함수"""
    parser = argparse.ArgumentParser(
        description='문서 교차 검증 시스템 - 사업자등록증, 견적서, 거래명세서, 검수서 검증',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
사용 예시:
  # 모든 문서 검증 (텍스트 리포트)
  python cli_validator.py -b 사업자등록증.pdf -q 견적서.pdf -t 거래명세서.pdf -i 검수서.pdf

  # HTML 리포트 생성
  python cli_validator.py -q 견적서.pdf -t 거래명세서.pdf -o report.html -f html

  # JSON 리포트 생성
  python cli_validator.py -q 견적서.pdf -t 거래명세서.pdf -i 검수서.pdf -o report.json -f json
"""
    )

    # 문서 파일 인자
    parser.add_argument('-b', '--business-registration',
                       type=str,
                       help='사업자등록증 PDF 파일 경로')

    parser.add_argument('-q', '--quote',
                       type=str,
                       help='견적서 PDF 파일 경로')

    parser.add_argument('-t', '--transaction',
                       type=str,
                       help='거래명세서 PDF 파일 경로')

    parser.add_argument('-i', '--inspection',
                       type=str,
                       help='검수서 PDF 파일 경로')

    # 출력 옵션
    parser.add_argument('-o', '--output',
                       type=str,
                       help='리포트 출력 파일 경로 (지정하지 않으면 콘솔 출력)')

    parser.add_argument('-f', '--format',
                       type=str,
                       choices=['text', 'html', 'json'],
                       default='text',
                       help='리포트 형식 (기본값: text)')

    parser.add_argument('-v', '--verbose',
                       action='store_true',
                       help='상세 정보 출력')

    # OCR 옵션
    parser.add_argument('--no-ocr',
                       action='store_true',
                       help='OCR 비활성화 (이미지 PDF 처리 안함)')

    parser.add_argument('--tesseract-path',
                       type=str,
                       help='Tesseract 실행 파일 경로 (예: C:\\Program Files\\Tesseract-OCR\\tesseract.exe)')

    args = parser.parse_args()

    # 최소 1개의 문서가 제공되었는지 확인
    if not any([args.business_registration, args.quote, args.transaction, args.inspection]):
        parser.print_help()
        print("\n오류: 최소 1개 이상의 문서 파일을 제공해야 합니다.", file=sys.stderr)
        sys.exit(1)

    # 파일 존재 확인
    for arg_name, file_path in [
        ('사업자등록증', args.business_registration),
        ('견적서', args.quote),
        ('거래명세서', args.transaction),
        ('검수서', args.inspection)
    ]:
        if file_path and not Path(file_path).exists():
            print(f"오류: {arg_name} 파일을 찾을 수 없습니다: {file_path}", file=sys.stderr)
            sys.exit(1)

    # 검증 시스템 초기화
    use_ocr = not args.no_ocr
    validator = DocumentCrossValidator(
        use_ocr=use_ocr,
        tesseract_path=args.tesseract_path
    )

    print("=" * 60)
    print("문서 교차 검증 시스템".center(60))
    print("=" * 60)
    print()

    # 문서 로드
    try:
        if args.business_registration:
            print(f"사업자등록증 로드 중: {args.business_registration}")
            validator.load_business_registration(args.business_registration)

        if args.quote:
            print(f"견적서 로드 중: {args.quote}")
            validator.load_quote(args.quote)

        if args.transaction:
            print(f"거래명세서 로드 중: {args.transaction}")
            validator.load_transaction_statement(args.transaction)

        if args.inspection:
            print(f"검수서 로드 중: {args.inspection}")
            validator.load_inspection_certificate(args.inspection)

        print()

        # 상세 정보 출력
        if args.verbose:
            print(validator.get_summary())
            print()

        # 검증 실행
        print("문서 검증 중...")
        result = validator.validate_and_report(
            output_path=args.output,
            report_format=args.format
        )

        # 결과 요약
        print()
        print("=" * 60)
        if result.is_valid:
            print("✓ 검증 성공".center(60))
        else:
            print("✗ 검증 실패".center(60))
        print("=" * 60)
        print()
        print(f"총 검증 항목: {result.total_checks}개")
        print(f"성공률: {result.success_rate:.1f}%")
        print(f"오류: {result.error_count}개")
        print(f"경고: {result.warning_count}개")

        if args.output:
            print()
            print(f"리포트가 저장되었습니다: {args.output}")

        # 종료 코드 설정
        sys.exit(0 if result.is_valid else 1)

    except Exception as e:
        print(f"\n오류 발생: {str(e)}", file=sys.stderr)
        if args.verbose:
            import traceback
            traceback.print_exc()
        sys.exit(2)


if __name__ == '__main__':
    main()
