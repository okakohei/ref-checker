from typing import List, Literal
from pydantic import BaseModel, Field
from google import genai
from google.genai import types
from rules import SYSTEM_PROMPT


class ReferenceCheckItem(BaseModel):
    number: int = Field(description="文献番号")
    category: str = Field(description="判定した文献種別（学術雑誌、紀要、書籍、翻訳書、インターネット、法令など）")
    status: Literal["OK", "要修正"] = Field(description="記載要領に完全準拠していればOK、不備があれば要修正")
    issues: List[str] = Field(description="違反しているルールと具体的な問題点のリスト。OKの場合は空リスト")
    corrected_text: str = Field(description="記載要領に準拠させた修正案。斜体部分は *...* で囲む")


class BatchCheckResult(BaseModel):
    items: List[ReferenceCheckItem]


def check_references_batch(
    api_key: str,
    references_chunk: List[dict],
    model_name: str = "gemini-2.5-flash",
) -> List[dict]:
    """文献リストのチャンク（10件程度）をGemini APIでチェックする"""
    client = genai.Client(api_key=api_key)

    formatted_input = "\n".join(
        [f"[文献番号: {r['number']}] {r['marked_text']}" for r in references_chunk]
    )

    user_prompt = (
        "以下の引用文献リストを、システム指示の記載要領（医療安全管理学系）に従って厳密にチェックし、"
        "すべての文献についてJSON形式で結果を返してください。\n\n"
        f"{formatted_input}"
    )

    response = client.models.generate_content(
        model=model_name,
        contents=user_prompt,
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_PROMPT,
            response_mime_type="application/json",
            response_schema=BatchCheckResult,
            temperature=0.0,
        ),
    )

    parsed = BatchCheckResult.model_validate_json(response.text)
    return [item.model_dump() for item in parsed.items]