#!/usr/bin/env python3
"""
회의록 요약 결과를 .docx 파일로 저장하는 스크립트.

Usage:
    python3 make_docx.py <json_file> [output_path]

JSON 형식:
{
  "title": "회의록_2026-02-20_1400",
  "summary": "회의 주제 한 줄 요약",
  "decisions": ["결정사항1", "결정사항2"],
  "actions": ["담당자: 내용 (기한: 날짜)", "..."],
  "notes": ["기타 논의1"]   // 선택, 없으면 생략
}
"""

import json
import sys
import os
from pathlib import Path

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("python-docx가 설치되지 않았습니다. 설치 중...", file=sys.stderr)
    os.system("pip3 install python-docx -q")
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH


def make_docx(data: dict, output_path: str):
    doc = Document()

    # 제목
    title = doc.add_heading(data["title"], 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph()

    # 회의 요약
    doc.add_heading("📋 회의 요약", level=2)
    doc.add_paragraph(data["summary"])
    doc.add_paragraph()

    # 핵심 결정사항
    doc.add_heading("✅ 핵심 결정사항", level=2)
    for item in data["decisions"]:
        doc.add_paragraph(item, style="List Bullet")
    doc.add_paragraph()

    # 액션아이템
    doc.add_heading("📌 액션아이템", level=2)
    for item in data["actions"]:
        doc.add_paragraph(f"☐  {item}", style="List Bullet")

    # 기타 논의사항 (선택)
    notes = data.get("notes", [])
    if notes:
        doc.add_paragraph()
        doc.add_heading("🗒️ 기타 논의사항", level=2)
        for item in notes:
            doc.add_paragraph(item, style="List Bullet")

    doc.save(output_path)
    print(f"저장 완료: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 make_docx.py <json_file> [output_path]")
        sys.exit(1)

    json_file = sys.argv[1]
    with open(json_file, "r", encoding="utf-8") as f:
        data = json.load(f)

    # 출력 경로: 인자로 지정하거나 기본값은 Desktop
    if len(sys.argv) >= 3:
        output_path = sys.argv[2]
    else:
        desktop = Path.home() / "Desktop"
        output_path = str(desktop / f"{data['title']}.docx")

    make_docx(data, output_path)
