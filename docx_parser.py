import re
from io import BytesIO
from typing import List, Dict, Tuple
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


def expand_citation_numbers(expr: str) -> List[int]:
    """'10,11' や '10-12' を [10, 11], [10, 11, 12] に展開する"""
    nums = []
    for part in expr.split(","):
        part = part.strip()
        if "-" in part:
            bounds = part.split("-")
            if len(bounds) == 2 and bounds[0].isdigit() and bounds[1].isdigit():
                start, end = int(bounds[0]), int(bounds[1])
                if start <= end and (end - start) < 100:
                    nums.extend(range(start, end + 1))
        elif part.isdigit():
            nums.append(int(part))
    return nums


def parse_docx(file_bytes: bytes) -> Dict:
    """
    DOCXを解析し、以下を返す:
    - body_citations: 本文中の上付き引用番号の出現リスト（出現順）
    - references: 文献リスト項目（段落インデックス、番号、生テキスト、斜体マーク付きテキスト）
    - ref_section_found: 文献見出しが見つかったか
    """
    doc = Document(BytesIO(file_bytes))
    ref_heading_pattern = re.compile(r"^(引用文献|参考文献|文献)$")
    ref_item_pattern = re.compile(r"^(\d+)\s*[\)）]")

    in_ref_section = False
    body_citations: List[int] = []
    references: List[Dict] = []

    for idx, para in enumerate(doc.paragraphs):
        raw_text = para.text.strip()
        if not raw_text:
            continue

        # 文献セクションの開始判定
        if ref_heading_pattern.match(raw_text.replace(" ", "").replace("　", "")):
            in_ref_section = True
            continue

        if not in_ref_section:
            # 本文中：上付き文字の連続テキストから引用番号を抽出
            sup_buffer = ""
            for run in para.runs:
                if run.font.superscript:
                    sup_buffer += run.text
                else:
                    if sup_buffer:
                        for m in re.finditer(r"(\d+(?:[-,]\d+)*)\)", sup_buffer):
                            body_citations.extend(expand_citation_numbers(m.group(1)))
                        sup_buffer = ""
            if sup_buffer:
                for m in re.finditer(r"(\d+(?:[-,]\d+)*)\)", sup_buffer):
                    body_citations.extend(expand_citation_numbers(m.group(1)))
        else:
            # 文献セクション内：番号付き文献を抽出（付録等の見出しが来たら終了）
            if re.match(r"^(付録|資料|謝辞|Appendix)", raw_text):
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
        "ref_section_found": in_ref_section,
        "body_citations": body_citations,
        "references": references,
    }


def check_citation_consistency(body_citations: List[int], references: List[Dict]) -> List[str]:
    """本文中の引用番号と文献リストの整合性・引用順をチェック"""
    warnings = []
    ref_nums = [r["number"] for r in references]
    ref_set = set(ref_nums)
    body_set = set(body_citations)

    # 1. リストの連番チェック
    expected = list(range(1, len(ref_nums) + 1))
    if ref_nums != expected:
        warnings.append(f"文献リストの番号が1からの連番になっていません（検出数: {len(ref_nums)}件）。")

    # 2. 本文で引用されているがリストにない番号
    missing_in_list = sorted(body_set - ref_set)
    if missing_in_list:
        warnings.append(f"本文中で引用されていますが、文献リストに見当たらない番号があります: {missing_in_list}")

    # 3. リストにあるが本文で未引用の番号
    uncited = sorted(ref_set - body_set)
    if uncited and body_citations:
        warnings.append(f"文献リストに記載されていますが、本文中の上付き引用として検出されなかった番号があります: {uncited}（※上付き設定漏れ、または未引用の可能性があります）")

    # 4. 引用順のチェック（初出順が昇順か）
    seen = []
    for n in body_citations:
        if n not in seen:
            seen.append(n)
    if seen and seen != sorted(seen):
        # 最初に順番が逆転した箇所を特定
        for i in range(1, len(seen)):
            if seen[i] < seen[i - 1]:
                warnings.append(f"本文中の引用順が昇順になっていません（{seen[i-1]}) の後に初出の {seen[i]}) が出現しています）。")
                break

    return warnings


def create_annotated_docx(file_bytes: bytes, references: List[Dict], results_map: Dict[int, Dict]) -> bytes:
    """元のDOCXの文献各項目の下に、赤字で指摘と修正案を追記した確認用DOCXを生成"""
    doc = Document(BytesIO(file_bytes))
    # 後ろの段落から挿入しないとインデックスがずれるため逆順で処理
    for ref in reversed(references):
        num = ref["number"]
        res = results_map.get(num)
        if not res or res["status"] == "OK":
            continue

        para_idx = ref["para_idx"]
        target_para = doc.paragraphs[para_idx]

        # 指摘内容をまとめる
        issues_str = " / ".join(res["issues"])
        note_text = f"【要修正 ({res['category']})】{issues_str}\n【修正案】{res['corrected_text']}"

        # 次の段落の前に挿入（末尾の場合は末尾に追加）
        if para_idx + 1 < len(doc.paragraphs):
            new_p = doc.paragraphs[para_idx + 1].insert_paragraph_before()
        else:
            new_p = doc.add_paragraph()

        run = new_p.add_run(note_text)
        run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)  # 赤字

    out = BytesIO()
    doc.save(out)
    return out.getvalue()