#!/usr/bin/env python3
"""
문서 교차 검증 시스템 - GUI 인터페이스
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path
import threading

from ..document_cross_validator import DocumentCrossValidator


class DocumentValidatorGUI:
    """문서 검증 GUI 애플리케이션"""

    def __init__(self, root):
        """
        GUI 초기화

        Args:
            root: tkinter 루트 윈도우
        """
        self.root = root
        self.root.title("문서 교차 검증 시스템")
        self.root.geometry("900x700")

        # 검증 시스템
        self.validator = DocumentCrossValidator()

        # 파일 경로 저장
        self.file_paths = {
            'business_registration': tk.StringVar(),
            'quote': tk.StringVar(),
            'transaction': tk.StringVar(),
            'inspection': tk.StringVar()
        }

        # GUI 구성
        self._create_widgets()

    def _create_widgets(self):
        """GUI 위젯 생성"""
        # 메인 프레임
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 타이틀
        title_label = ttk.Label(
            main_frame,
            text="📋 문서 교차 검증 시스템",
            font=("맑은 고딕", 16, "bold")
        )
        title_label.grid(row=0, column=0, columnspan=3, pady=10)

        # 설명
        desc_label = ttk.Label(
            main_frame,
            text="사업자등록증, 견적서, 거래명세서, 검수서를 업로드하여 교차 검증을 수행합니다.",
            font=("맑은 고딕", 9)
        )
        desc_label.grid(row=1, column=0, columnspan=3, pady=5)

        # 구분선
        ttk.Separator(main_frame, orient=tk.HORIZONTAL).grid(
            row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10
        )

        # 파일 선택 섹션
        file_frame = ttk.LabelFrame(main_frame, text="문서 파일 선택", padding="10")
        file_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=5)

        # 사업자등록증
        self._create_file_input(file_frame, 0, "사업자등록증:", 'business_registration')

        # 견적서
        self._create_file_input(file_frame, 1, "견적서:", 'quote')

        # 거래명세서
        self._create_file_input(file_frame, 2, "거래명세서:", 'transaction')

        # 검수서
        self._create_file_input(file_frame, 3, "검수서:", 'inspection')

        # 검증 버튼
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=4, column=0, columnspan=3, pady=10)

        validate_btn = ttk.Button(
            button_frame,
            text="검증 실행",
            command=self._run_validation,
            width=20
        )
        validate_btn.pack(side=tk.LEFT, padx=5)

        clear_btn = ttk.Button(
            button_frame,
            text="초기화",
            command=self._clear_all,
            width=20
        )
        clear_btn.pack(side=tk.LEFT, padx=5)

        # 결과 섹션
        result_frame = ttk.LabelFrame(main_frame, text="검증 결과", padding="10")
        result_frame.grid(row=5, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)

        # 결과 텍스트 영역
        self.result_text = scrolledtext.ScrolledText(
            result_frame,
            width=100,
            height=20,
            font=("맑은 고딕", 9)
        )
        self.result_text.pack(fill=tk.BOTH, expand=True)

        # 리포트 저장 버튼
        report_frame = ttk.Frame(main_frame)
        report_frame.grid(row=6, column=0, columnspan=3, pady=5)

        ttk.Button(
            report_frame,
            text="텍스트 리포트 저장",
            command=lambda: self._save_report('text'),
            width=20
        ).pack(side=tk.LEFT, padx=5)

        ttk.Button(
            report_frame,
            text="HTML 리포트 저장",
            command=lambda: self._save_report('html'),
            width=20
        ).pack(side=tk.LEFT, padx=5)

        ttk.Button(
            report_frame,
            text="JSON 리포트 저장",
            command=lambda: self._save_report('json'),
            width=20
        ).pack(side=tk.LEFT, padx=5)

        # 그리드 크기 조정
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(5, weight=1)

    def _create_file_input(self, parent, row, label_text, var_name):
        """파일 입력 위젯 생성"""
        ttk.Label(parent, text=label_text, width=15).grid(
            row=row, column=0, sticky=tk.W, padx=5, pady=5
        )

        entry = ttk.Entry(parent, textvariable=self.file_paths[var_name], width=50)
        entry.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=5, pady=5)

        browse_btn = ttk.Button(
            parent,
            text="찾아보기",
            command=lambda: self._browse_file(var_name),
            width=12
        )
        browse_btn.grid(row=row, column=2, padx=5, pady=5)

        parent.columnconfigure(1, weight=1)

    def _browse_file(self, var_name):
        """파일 선택 대화상자"""
        filename = filedialog.askopenfilename(
            title="PDF 파일 선택",
            filetypes=[("PDF 파일", "*.pdf"), ("모든 파일", "*.*")]
        )
        if filename:
            self.file_paths[var_name].set(filename)

    def _clear_all(self):
        """모든 입력 및 결과 초기화"""
        for var in self.file_paths.values():
            var.set("")

        self.result_text.delete(1.0, tk.END)
        self.validator.reset()

    def _run_validation(self):
        """검증 실행"""
        # 최소 1개 파일 확인
        if not any(var.get() for var in self.file_paths.values()):
            messagebox.showwarning(
                "입력 오류",
                "최소 1개 이상의 문서 파일을 선택해주세요."
            )
            return

        # 파일 존재 확인
        for doc_type, var in self.file_paths.items():
            file_path = var.get()
            if file_path and not Path(file_path).exists():
                messagebox.showerror(
                    "파일 오류",
                    f"파일을 찾을 수 없습니다:\n{file_path}"
                )
                return

        # 결과 영역 초기화
        self.result_text.delete(1.0, tk.END)
        self.result_text.insert(tk.END, "검증 중...\n")

        # 별도 스레드에서 검증 실행
        thread = threading.Thread(target=self._perform_validation)
        thread.start()

    def _perform_validation(self):
        """실제 검증 수행 (별도 스레드)"""
        try:
            # 문서 로드
            self._update_result("문서 로드 중...\n")

            if self.file_paths['business_registration'].get():
                self.validator.load_business_registration(
                    self.file_paths['business_registration'].get()
                )
                self._update_result("✓ 사업자등록증 로드 완료\n")

            if self.file_paths['quote'].get():
                self.validator.load_quote(self.file_paths['quote'].get())
                self._update_result("✓ 견적서 로드 완료\n")

            if self.file_paths['transaction'].get():
                self.validator.load_transaction_statement(
                    self.file_paths['transaction'].get()
                )
                self._update_result("✓ 거래명세서 로드 완료\n")

            if self.file_paths['inspection'].get():
                self.validator.load_inspection_certificate(
                    self.file_paths['inspection'].get()
                )
                self._update_result("✓ 검수서 로드 완료\n")

            self._update_result("\n검증 실행 중...\n\n")

            # 검증 실행
            result = self.validator.validate()

            # 결과 표시
            self._update_result("=" * 60 + "\n")
            if result.is_valid:
                self._update_result("✓ 검증 성공\n", "success")
            else:
                self._update_result("✗ 검증 실패\n", "error")
            self._update_result("=" * 60 + "\n\n")

            self._update_result(result.get_summary() + "\n\n")

            # 오류 표시
            if result.errors:
                self._update_result(f"오류 목록 ({len(result.errors)}개):\n", "error")
                self._update_result("-" * 60 + "\n")
                for i, error in enumerate(result.errors, 1):
                    self._update_result(f"{i}. {error}\n")
                self._update_result("\n")

            # 경고 표시
            if result.warnings:
                self._update_result(f"경고 목록 ({len(result.warnings)}개):\n", "warning")
                self._update_result("-" * 60 + "\n")
                for i, warning in enumerate(result.warnings, 1):
                    self._update_result(f"{i}. {warning}\n")
                self._update_result("\n")

            # 검증 완료 메시지
            if result.is_valid:
                self.root.after(0, lambda: messagebox.showinfo(
                    "검증 완료",
                    "문서 검증이 성공적으로 완료되었습니다."
                ))
            else:
                self.root.after(0, lambda: messagebox.showwarning(
                    "검증 실패",
                    f"검증에 실패했습니다.\n오류: {result.error_count}개, 경고: {result.warning_count}개"
                ))

        except Exception as e:
            self._update_result(f"\n오류 발생: {str(e)}\n", "error")
            self.root.after(0, lambda: messagebox.showerror(
                "오류",
                f"검증 중 오류가 발생했습니다:\n{str(e)}"
            ))

    def _update_result(self, text, tag=None):
        """결과 텍스트 업데이트"""
        def update():
            self.result_text.insert(tk.END, text, tag)
            self.result_text.see(tk.END)

        self.root.after(0, update)

    def _save_report(self, format_type):
        """리포트 저장"""
        # 검증 결과가 있는지 확인
        if not hasattr(self.validator, '_last_result'):
            # 검증 실행
            result = self.validator.validate()
        else:
            result = self.validator._last_result

        # 파일 저장 대화상자
        extensions = {
            'text': ('텍스트 파일', '*.txt'),
            'html': ('HTML 파일', '*.html'),
            'json': ('JSON 파일', '*.json')
        }

        filename = filedialog.asksaveasfilename(
            title=f"{format_type.upper()} 리포트 저장",
            defaultextension=extensions[format_type][1],
            filetypes=[extensions[format_type], ("모든 파일", "*.*")]
        )

        if filename:
            try:
                self.validator.report_generator.save_report(result, filename, format_type)
                messagebox.showinfo(
                    "저장 완료",
                    f"리포트가 저장되었습니다:\n{filename}"
                )
            except Exception as e:
                messagebox.showerror(
                    "저장 오류",
                    f"리포트 저장 중 오류가 발생했습니다:\n{str(e)}"
                )


def main():
    """GUI 애플리케이션 실행"""
    root = tk.Tk()
    app = DocumentValidatorGUI(root)
    root.mainloop()


if __name__ == '__main__':
    main()
