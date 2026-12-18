import re
from io import BytesIO
from typing import List, Dict
from docx import Document
from docx.shared import RGBColor


def paragraph_to_markdown_italic(paragraph) -> str:
    """段落のテキストを取得しつつ、斜体(italic)のrunを *...* で囲む"""
    parts = []
    in_italic = False
    for run in paragraph.runs:
        text = run.text
        if not text:
            continue
        is_italic = bool(run.italic)
        if is_italic and not in_italic:
            parts.append("*")
            in_italic = True
        elif not is_italic and in_italic:
            parts.append("*")
            in_italic = False
        parts.append(text)
    if in_italic:
        parts.append("*")
    return "".join(parts).strip()


def parse_docx(file_bytes: bytes) -> Dict:
    """
    文献リスト用DOCXを解析し、番号付き文献項目を抽出する。
    「文献」「引用文献」「参考文献」の見出しがあればその直後から抽出し、
    見出しがない場合はファイル先頭から番号付き文献（1) 等）を抽出する。
    """
    doc = Document(BytesIO(file_bytes))
    ref_heading_pattern = re.compile(r"^(引用文献|参考文献|文献)$")
    ref_item_pattern = re.compile(r"^(\d+)\s*[\)）]")

    # 見出しの有無を確認
    heading_idx = None
    for idx, para in enumerate(doc.paragraphs):
        cleaned = para.text.strip().replace(" ", "").replace("　", "")
        if ref_heading_pattern.match(cleaned):
            heading_idx = idx
            break

    start_idx = (heading_idx + 1) if heading_idx is not None else 0
    references: List[Dict] = []

    for idx in range(start_idx, len(doc.paragraphs)):
        para = doc.paragraphs[idx]
        raw_text = para.text.strip()
        if not raw_text:
            continue

        # 付録等の見出しが来たら終了
        if references and re.match(r"^(付録|資料|謝辞|Appendix)", raw_text):
            break

        m = ref_item_pattern.match(raw_text)
        md_text = paragraph_to_markdown_italic(para)
        if m:
            references.append({
                "para_idx": idx,
                "number": int(m.group(1)),
                "raw_text": raw_text,
                "marked_text": md_text,
            })
        elif references:
            # 1つの文献が改行で複数段落に分かれている場合の結合
            references[-1]["raw_text"] += " " + raw_text
            references[-1]["marked_text"] += " " + md_text

    return {
        "references": references,
    }


def check_numbering(references: List[Dict]) -> List[str]:
    """文献リストの番号が1からの連番になっているかチェック"""
    warnings = []
    ref_nums = [r["number"] for r in references]
    expected = list(range(1, len(ref_nums) + 1))
    if ref_nums != expected:
        missing = sorted(set(expected) - set(ref_nums))
        duplicates = sorted(set(n for n in ref_nums if ref_nums.count(n) > 1))
        msg = f"文献番号が1からの連番になっていません（検出数: {len(ref_nums)}件）。"
        if missing:
            msg += f" 抜けている番号: {missing}"
        if duplicates:
            msg += f" 重複している番号: {duplicates}"
        warnings.append(msg)
    return warnings


def create_annotated_docx(file_bytes: bytes, references: List[Dict], results_map: Dict[int, Dict]) -> bytes:
    """元のDOCXの文献各項目の下に、赤字で指摘と修正案を追記した確認用DOCXを生成"""
    doc = Document(BytesIO(file_bytes))
    for ref in reversed(references):
        num = ref["number"]
        res = results_map.get(num)
        if not res or res["status"] == "OK":
            continue

        para_idx = ref["para_idx"]
        issues_str = " / ".join(res["issues"])
        note_text = f"【要修正 ({res['category']})】{issues_str}\n【修正案】{res['corrected_text']}"

        if para_idx + 1 < len(doc.paragraphs):
            new_p = doc.paragraphs[para_idx + 1].insert_paragraph_before()
        else:
            new_p = doc.add_paragraph()

        run = new_p.add_run(note_text)
        run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)

    out = BytesIO()
    doc.save(out)
    return out.getvalue()
