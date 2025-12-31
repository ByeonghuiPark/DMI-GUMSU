#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - 검증 결과 리포트 생성기
"""

import json
from typing import Optional
from datetime import datetime
from ..models.document_models import ValidationResult, ValidationLevel


class ValidationReportGenerator:
    """검증 결과 리포트 생성기"""

    @staticmethod
    def generate_text_report(result: ValidationResult) -> str:
        """
        텍스트 형식 리포트 생성

        Args:
            result: 검증 결과

        Returns:
            텍스트 리포트
        """
        lines = []

        # 헤더
        lines.append("=" * 80)
        lines.append("문서 교차 검증 결과 리포트".center(80))
        lines.append("=" * 80)
        lines.append("")

        # 검증 시간
        if result.validation_started_at and result.validation_completed_at:
            duration = (result.validation_completed_at - result.validation_started_at).total_seconds()
            lines.append(f"검증 시작: {result.validation_started_at.strftime('%Y-%m-%d %H:%M:%S')}")
            lines.append(f"검증 완료: {result.validation_completed_at.strftime('%Y-%m-%d %H:%M:%S')}")
            lines.append(f"소요 시간: {duration:.2f}초")
            lines.append("")

        # 전체 결과
        lines.append("-" * 80)
        lines.append("전체 검증 결과")
        lines.append("-" * 80)
        lines.append(result.get_summary())
        lines.append("")

        # 오류 목록
        if result.errors:
            lines.append("-" * 80)
            lines.append(f"오류 목록 ({len(result.errors)}개)")
            lines.append("-" * 80)
            for i, error in enumerate(result.errors, 1):
                lines.append(f"{i}. {error}")
            lines.append("")

        # 경고 목록
        if result.warnings:
            lines.append("-" * 80)
            lines.append(f"경고 목록 ({len(result.warnings)}개)")
            lines.append("-" * 80)
            for i, warning in enumerate(result.warnings, 1):
                lines.append(f"{i}. {warning}")
            lines.append("")

        # 정보 목록
        if result.info:
            lines.append("-" * 80)
            lines.append(f"정보 목록 ({len(result.info)}개)")
            lines.append("-" * 80)
            for i, info in enumerate(result.info, 1):
                lines.append(f"{i}. {info}")
            lines.append("")

        # 푸터
        lines.append("=" * 80)
        lines.append(f"리포트 생성 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        lines.append("=" * 80)

        return "\n".join(lines)

    @staticmethod
    def generate_html_report(result: ValidationResult) -> str:
        """
        HTML 형식 리포트 생성

        Args:
            result: 검증 결과

        Returns:
            HTML 리포트
        """
        html = """
<!DOCTYPE html>
<html lang="ko">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>문서 교차 검증 결과</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background-color: #f5f5f5;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            padding: 30px;
            border-radius: 8px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
        }
        h1 {
            color: #333;
            border-bottom: 3px solid #4CAF50;
            padding-bottom: 10px;
        }
        .summary {
            background: #f9f9f9;
            padding: 20px;
            border-radius: 5px;
            margin: 20px 0;
        }
        .summary-item {
            margin: 10px 0;
            font-size: 16px;
        }
        .status {
            display: inline-block;
            padding: 5px 15px;
            border-radius: 20px;
            font-weight: bold;
            margin-left: 10px;
        }
        .status.success {
            background: #4CAF50;
            color: white;
        }
        .status.fail {
            background: #f44336;
            color: white;
        }
        .section {
            margin: 30px 0;
        }
        .section h2 {
            color: #555;
            border-bottom: 2px solid #ddd;
            padding-bottom: 5px;
        }
        .error-list, .warning-list, .info-list {
            list-style: none;
            padding: 0;
        }
        .error-item, .warning-item, .info-item {
            padding: 15px;
            margin: 10px 0;
            border-radius: 5px;
            border-left: 4px solid;
        }
        .error-item {
            background: #ffebee;
            border-color: #f44336;
        }
        .warning-item {
            background: #fff3e0;
            border-color: #ff9800;
        }
        .info-item {
            background: #e3f2fd;
            border-color: #2196F3;
        }
        .field-name {
            font-weight: bold;
            color: #333;
        }
        .message {
            margin: 5px 0;
        }
        .details {
            font-size: 14px;
            color: #666;
            margin-top: 5px;
        }
        .footer {
            text-align: center;
            margin-top: 40px;
            padding-top: 20px;
            border-top: 1px solid #ddd;
            color: #999;
        }
        .progress-bar {
            width: 100%;
            height: 30px;
            background: #e0e0e0;
            border-radius: 15px;
            overflow: hidden;
            margin: 10px 0;
        }
        .progress-fill {
            height: 100%;
            background: linear-gradient(90deg, #4CAF50, #8BC34A);
            text-align: center;
            line-height: 30px;
            color: white;
            font-weight: bold;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>📋 문서 교차 검증 결과 리포트</h1>

        <div class="summary">
            <div class="summary-item">
                <strong>검증 결과:</strong>
                <span class="status {status_class}">{status_text}</span>
            </div>
            <div class="summary-item">
                <strong>총 검증 항목:</strong> {total_checks}개
            </div>
            <div class="summary-item">
                <strong>성공률:</strong>
                <div class="progress-bar">
                    <div class="progress-fill" style="width: {success_rate}%">{success_rate:.1f}%</div>
                </div>
            </div>
            <div class="summary-item">
                <strong>통과:</strong> {passed_checks}개 |
                <strong>실패:</strong> {failed_checks}개
            </div>
            <div class="summary-item">
                <strong>오류:</strong> {error_count}개 |
                <strong>경고:</strong> {warning_count}개 |
                <strong>정보:</strong> {info_count}개
            </div>
        </div>

        {errors_section}
        {warnings_section}
        {info_section}

        <div class="footer">
            <p>리포트 생성 시간: {timestamp}</p>
        </div>
    </div>
</body>
</html>
"""

        # 상태
        status_class = "success" if result.is_valid else "fail"
        status_text = "✓ 검증 성공" if result.is_valid else "✗ 검증 실패"

        # 오류 섹션
        errors_section = ""
        if result.errors:
            error_items = ""
            for error in result.errors:
                docs = ", ".join([dt.value for dt in error.document_types]) if error.document_types else ""
                details = ""
                if error.expected_value or error.actual_value:
                    details = f'<div class="details">예상값: {error.expected_value} | 실제값: {error.actual_value}</div>'
                if docs:
                    details += f'<div class="details">관련 문서: {docs}</div>'

                error_items += f"""
                <li class="error-item">
                    <div class="field-name">{error.field_name}</div>
                    <div class="message">{error.message}</div>
                    {details}
                </li>
                """

            errors_section = f"""
            <div class="section">
                <h2>❌ 오류 목록 ({len(result.errors)}개)</h2>
                <ul class="error-list">{error_items}</ul>
            </div>
            """

        # 경고 섹션
        warnings_section = ""
        if result.warnings:
            warning_items = ""
            for warning in result.warnings:
                docs = ", ".join([dt.value for dt in warning.document_types]) if warning.document_types else ""
                details = ""
                if warning.expected_value or warning.actual_value:
                    details = f'<div class="details">예상값: {warning.expected_value} | 실제값: {warning.actual_value}</div>'
                if docs:
                    details += f'<div class="details">관련 문서: {docs}</div>'

                warning_items += f"""
                <li class="warning-item">
                    <div class="field-name">{warning.field_name}</div>
                    <div class="message">{warning.message}</div>
                    {details}
                </li>
                """

            warnings_section = f"""
            <div class="section">
                <h2>⚠️ 경고 목록 ({len(result.warnings)}개)</h2>
                <ul class="warning-list">{warning_items}</ul>
            </div>
            """

        # 정보 섹션
        info_section = ""
        if result.info:
            info_items = ""
            for info_item in result.info:
                docs = ", ".join([dt.value for dt in info_item.document_types]) if info_item.document_types else ""
                details = ""
                if docs:
                    details = f'<div class="details">관련 문서: {docs}</div>'

                info_items += f"""
                <li class="info-item">
                    <div class="field-name">{info_item.field_name}</div>
                    <div class="message">{info_item.message}</div>
                    {details}
                </li>
                """

            info_section = f"""
            <div class="section">
                <h2>ℹ️ 정보 목록 ({len(result.info)}개)</h2>
                <ul class="info-list">{info_items}</ul>
            </div>
            """

        # HTML 생성
        html = html.format(
            status_class=status_class,
            status_text=status_text,
            total_checks=result.total_checks,
            success_rate=result.success_rate,
            passed_checks=result.passed_checks,
            failed_checks=result.failed_checks,
            error_count=result.error_count,
            warning_count=result.warning_count,
            info_count=len(result.info),
            errors_section=errors_section,
            warnings_section=warnings_section,
            info_section=info_section,
            timestamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        )

        return html

    @staticmethod
    def generate_json_report(result: ValidationResult) -> str:
        """
        JSON 형식 리포트 생성

        Args:
            result: 검증 결과

        Returns:
            JSON 리포트
        """
        report = {
            "is_valid": result.is_valid,
            "summary": {
                "total_checks": result.total_checks,
                "passed_checks": result.passed_checks,
                "failed_checks": result.failed_checks,
                "success_rate": round(result.success_rate, 2),
                "error_count": result.error_count,
                "warning_count": result.warning_count,
                "info_count": len(result.info)
            },
            "errors": [
                {
                    "level": error.level.value,
                    "field_name": error.field_name,
                    "message": error.message,
                    "expected_value": str(error.expected_value) if error.expected_value else None,
                    "actual_value": str(error.actual_value) if error.actual_value else None,
                    "document_types": [dt.value for dt in error.document_types]
                }
                for error in result.errors
            ],
            "warnings": [
                {
                    "level": warning.level.value,
                    "field_name": warning.field_name,
                    "message": warning.message,
                    "expected_value": str(warning.expected_value) if warning.expected_value else None,
                    "actual_value": str(warning.actual_value) if warning.actual_value else None,
                    "document_types": [dt.value for dt in warning.document_types]
                }
                for warning in result.warnings
            ],
            "info": [
                {
                    "level": info.level.value,
                    "field_name": info.field_name,
                    "message": info.message,
                    "document_types": [dt.value for dt in info.document_types]
                }
                for info in result.info
            ],
            "validation_time": {
                "started_at": result.validation_started_at.isoformat() if result.validation_started_at else None,
                "completed_at": result.validation_completed_at.isoformat() if result.validation_completed_at else None
            },
            "generated_at": datetime.now().isoformat()
        }

        return json.dumps(report, ensure_ascii=False, indent=2)

    @staticmethod
    def save_report(result: ValidationResult, output_path: str, format: str = "text"):
        """
        리포트를 파일로 저장

        Args:
            result: 검증 결과
            output_path: 출력 파일 경로
            format: 리포트 형식 (text, html, json)
        """
        if format == "text":
            content = ValidationReportGenerator.generate_text_report(result)
        elif format == "html":
            content = ValidationReportGenerator.generate_html_report(result)
        elif format == "json":
            content = ValidationReportGenerator.generate_json_report(result)
        else:
            raise ValueError(f"지원하지 않는 형식: {format}")

        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(content)
