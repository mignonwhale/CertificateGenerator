"""엑셀 명단 + PPT 템플릿으로 참석자별 PDF 수료증을 생성한다.

사용법:
    python src/generate_certificates.py
    python src/generate_certificates.py --excel docs/list.xlsx --template docs/수료증.pptx --output output

처리 방식은 docs/dev-plan.md의 A방식(PPT 텍스트 치환 -> PDF 변환)을 따른다.
"""

import argparse
import os
import re
import sys
import tempfile

import openpyxl
import win32com.client
from pptx import Presentation

NAME_SHAPE = "Text 5"
DATE_SHAPE = "Text 7"
PP_SAVE_AS_PDF = 32
INVALID_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|]')


def read_participants(excel_path):
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(min_row=2, values_only=True))

    participants = []
    for row in rows:
        no, name, company, email, date = row[:5]
        if no is None and name is None:
            continue
        participants.append(
            {
                "no": no,
                "name": (name or "").strip(),
                "company": (company or "").strip(),
                "email": (email or "").strip() if email else "",
                "date": date,
            }
        )
    return participants


def sanitize_filename(value):
    cleaned = INVALID_FILENAME_CHARS.sub("_", str(value))
    return cleaned.strip().strip(".") or "_"


def format_date(date_value):
    if date_value is None:
        return ""
    return f"{date_value.year}년 {date_value.month:02d}월 {date_value.day:02d}일"


def fill_certificate(template_path, name, date_str, output_pptx_path):
    prs = Presentation(template_path)
    slide = prs.slides[0]

    shapes_by_name = {shape.name: shape for shape in slide.shapes}

    name_shape = shapes_by_name.get(NAME_SHAPE)
    if name_shape is None or not name_shape.has_text_frame:
        raise RuntimeError(f"템플릿에서 이름 도형({NAME_SHAPE})을 찾을 수 없습니다.")
    name_shape.text_frame.paragraphs[0].runs[0].text = name

    date_shape = shapes_by_name.get(DATE_SHAPE)
    if date_shape is not None and date_shape.has_text_frame and date_str:
        date_shape.text_frame.paragraphs[0].runs[0].text = date_str

    prs.save(output_pptx_path)


class PowerPointConverter:
    """PowerPoint COM 프로세스를 한 번만 띄워 여러 PPT를 PDF로 변환한다."""

    def __enter__(self):
        self.app = win32com.client.Dispatch("PowerPoint.Application")
        self.app.Visible = 1
        return self

    def convert(self, pptx_path, pdf_path):
        pres = self.app.Presentations.Open(
            os.path.abspath(pptx_path), ReadOnly=True, Untitled=False, WithWindow=False
        )
        try:
            pres.SaveAs(os.path.abspath(pdf_path), PP_SAVE_AS_PDF)
        finally:
            pres.Close()

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.app.Quit()


def generate_all(excel_path, template_path, output_dir, log=print):
    participants = read_participants(excel_path)
    os.makedirs(output_dir, exist_ok=True)

    results = {"success": [], "failed": []}

    with tempfile.TemporaryDirectory() as tmp_dir, PowerPointConverter() as converter:
        for p in participants:
            label = f"No.{p['no']} {p['name']}"
            try:
                if not p["name"]:
                    raise RuntimeError("이름이 비어 있습니다.")

                date_str = format_date(p["date"])
                tmp_pptx = os.path.join(tmp_dir, f"{p['no']}.pptx")
                fill_certificate(template_path, p["name"], date_str, tmp_pptx)

                filename = sanitize_filename(
                    f"{p['no']}_{p['name']}_{p['company']}"
                ) + ".pdf"
                pdf_path = os.path.join(output_dir, filename)

                converter.convert(tmp_pptx, pdf_path)
                results["success"].append((label, pdf_path))
                log(f"[OK] {label} -> {pdf_path}")
            except Exception as exc:  # noqa: BLE001 - 각 행 실패를 기록하고 계속 진행
                results["failed"].append((label, str(exc)))
                log(f"[FAIL] {label}: {exc}")

    return results


def parse_args():
    parser = argparse.ArgumentParser(description="엑셀 명단으로 PDF 수료증 일괄 생성")
    parser.add_argument("--excel", default="docs/list.xlsx", help="참석자 명단 엑셀 경로")
    parser.add_argument("--template", default="docs/수료증.pptx", help="PPT 템플릿 경로")
    parser.add_argument("--output", default="output", help="PDF 출력 폴더")
    return parser.parse_args()


def main():
    args = parse_args()
    results = generate_all(args.excel, args.template, args.output)

    total = len(results["success"]) + len(results["failed"])
    print(f"\n완료: 성공 {len(results['success'])}/{total}, 실패 {len(results['failed'])}")
    if results["failed"]:
        print("실패 목록:")
        for label, reason in results["failed"]:
            print(f"  - {label}: {reason}")
        sys.exit(1)


if __name__ == "__main__":
    main()
