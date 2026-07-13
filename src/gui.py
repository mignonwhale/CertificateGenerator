"""수료증 자동 생성기 GUI.

PPT 템플릿, 엑셀 명단, 출력 폴더를 파일 탐색기로 선택해서
참석자별 PDF 수료증을 일괄 생성하는 데스크톱 창.
"""

import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

from generate_certificates import generate_all

DONE_SENTINEL = object()


class CertificateApp:
    def __init__(self, root):
        self.root = root
        self.root.title("수료증 자동 생성기")
        self.root.geometry("640x480")
        self.root.minsize(560, 420)

        self.template_path = tk.StringVar()
        self.excel_path = tk.StringVar()
        self.output_dir = tk.StringVar(value=os.path.join(os.getcwd(), "output"))

        self.log_queue = queue.Queue()
        self.worker_thread = None

        self._build_widgets()

    def _build_widgets(self):
        pad = {"padx": 8, "pady": 6}

        form = ttk.Frame(self.root)
        form.pack(fill="x", **pad)
        form.columnconfigure(1, weight=1)

        self._add_path_row(form, 0, "PPT 템플릿", self.template_path, self._browse_template)
        self._add_path_row(form, 1, "엑셀 명단", self.excel_path, self._browse_excel)
        self._add_path_row(form, 2, "출력 폴더", self.output_dir, self._browse_output)

        self.start_button = ttk.Button(self.root, text="PDF 생성 시작", command=self._start)
        self.start_button.pack(pady=4)

        self.progress = ttk.Progressbar(self.root, mode="indeterminate")
        self.progress.pack(fill="x", padx=8, pady=(0, 6))

        self.log_text = scrolledtext.ScrolledText(self.root, state="disabled", height=16)
        self.log_text.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        self.status_label = ttk.Label(self.root, text="대기 중")
        self.status_label.pack(anchor="w", padx=8, pady=(0, 8))

    def _add_path_row(self, parent, row, label, var, command):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w")
        entry = ttk.Entry(parent, textvariable=var, state="readonly")
        entry.grid(row=row, column=1, sticky="ew", padx=6)
        ttk.Button(parent, text="찾아보기", command=command).grid(row=row, column=2)

    def _browse_template(self):
        path = filedialog.askopenfilename(
            title="PPT 템플릿 선택", filetypes=[("PowerPoint 파일", "*.pptx")]
        )
        if path:
            self.template_path.set(path)

    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title="엑셀 명단 선택", filetypes=[("Excel 파일", "*.xlsx")]
        )
        if path:
            self.excel_path.set(path)

    def _browse_output(self):
        path = filedialog.askdirectory(title="출력 폴더 선택")
        if path:
            self.output_dir.set(path)

    def _start(self):
        template = self.template_path.get()
        excel = self.excel_path.get()
        output = self.output_dir.get()

        if not template or not os.path.isfile(template):
            messagebox.showwarning("입력 확인", "PPT 템플릿 파일을 선택해 주세요.")
            return
        if not excel or not os.path.isfile(excel):
            messagebox.showwarning("입력 확인", "엑셀 명단 파일을 선택해 주세요.")
            return
        if not output:
            messagebox.showwarning("입력 확인", "출력 폴더를 선택해 주세요.")
            return

        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state="disabled")

        self.start_button.configure(state="disabled")
        self.progress.start(12)
        self.status_label.configure(text="생성 중...")

        self.worker_thread = threading.Thread(
            target=self._run_worker, args=(excel, template, output), daemon=True
        )
        self.worker_thread.start()
        self.root.after(100, self._poll_queue)

    def _run_worker(self, excel, template, output):
        def log(message):
            self.log_queue.put(message)

        try:
            results = generate_all(excel, template, output, log=log)
            self.log_queue.put(DONE_SENTINEL)
            self.log_queue.put(results)
        except Exception as exc:  # noqa: BLE001 - GUI에 예외를 그대로 보여주기 위함
            log(f"[오류] {exc}")
            self.log_queue.put(DONE_SENTINEL)
            self.log_queue.put(None)

    def _poll_queue(self):
        try:
            while True:
                item = self.log_queue.get_nowait()
                if item is DONE_SENTINEL:
                    results = self.log_queue.get_nowait()
                    self._on_finished(results)
                    return
                self._append_log(item)
        except queue.Empty:
            pass

        self.root.after(100, self._poll_queue)

    def _append_log(self, message):
        self.log_text.configure(state="normal")
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state="disabled")

    def _on_finished(self, results):
        self.progress.stop()
        self.start_button.configure(state="normal")

        if results is None:
            self.status_label.configure(text="오류로 중단됨")
            messagebox.showerror("생성 실패", "생성 중 오류가 발생했습니다. 로그를 확인해 주세요.")
            return

        success_count = len(results["success"])
        fail_count = len(results["failed"])
        total = success_count + fail_count
        self.status_label.configure(text=f"완료: 성공 {success_count}/{total}, 실패 {fail_count}")

        if fail_count == 0:
            messagebox.showinfo("완료", f"총 {total}건 모두 PDF로 생성했습니다.")
        else:
            failed_names = "\n".join(f"- {label}: {reason}" for label, reason in results["failed"])
            messagebox.showwarning(
                "일부 실패",
                f"성공 {success_count}건, 실패 {fail_count}건입니다.\n\n{failed_names}",
            )


def main():
    root = tk.Tk()
    CertificateApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
