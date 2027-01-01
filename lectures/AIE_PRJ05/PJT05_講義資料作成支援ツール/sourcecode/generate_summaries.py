#!/usr/bin/env python3
"""Lec03 / Pre01 の PDF を要約し、テンプレートを継承した PPTX を生成する。"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import urllib.error
import urllib.request
from pathlib import Path
from typing import Iterable

import fitz
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER


TARGET_FOLDERS = {"lec03": "Lec03", "pre01": "Pre01"}
DEFAULT_SLIDES = 30


def clean_text(text: str) -> str:
    text = text.replace("\u00a0", " ").replace("\u2003", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    text = re.sub(r"©.*?(?:rights reserved|THE UNIVERSITY OF TOKYO)", "", text)
    text = re.sub(r"許諾なく撮影や第三者への開示を禁止します", "", text)
    text = re.sub(r"^\s*\d+\s*$", "", text, flags=re.MULTILINE)
    return text.strip()


def extract_pdf_text(path: Path) -> str:
    document = fitz.open(path)
    pages = []
    try:
        for page_number, page in enumerate(document, 1):
            page_text = clean_text(page.get_text("text"))
            if page_text:
                pages.append(f"【ページ {page_number}】\n{page_text}")
    finally:
        document.close()
    return "\n\n".join(pages)


def extract_folder_text(folder: Path) -> tuple[str, list[Path]]:
    pdf_paths = sorted(folder.glob("*.pdf"))
    if not pdf_paths:
        raise FileNotFoundError(f"{folder} に PDF がありません")
    parts = []
    for pdf_path in pdf_paths:
        print(f"PDF読込: {pdf_path.name}", file=sys.stderr)
        parts.append(f"=== {pdf_path.name} ===\n{extract_pdf_text(pdf_path)}")
    return "\n\n".join(parts), pdf_paths


def split_sentences(text: str) -> list[str]:
    text = clean_text(text)
    raw = re.split(r"(?<=[。！？])\s*|\n+", text)
    sentences = []
    for item in raw:
        item = re.sub(r"\s+", " ", item).strip(" ・•\t")
        if len(item) < 8:
            continue
        if re.fullmatch(r"[\d\s\-–—]+", item):
            continue
        if item.startswith("【ページ ") or item.startswith("=== "):
            continue
        sentences.append(item)
    return sentences


def distribute(sentences: list[str], count: int) -> list[list[str]]:
    if len(sentences) < count:
        return [sentences[i::count] for i in range(count)]
    chunks = [[] for _ in range(count)]
    for index, sentence in enumerate(sentences):
        chunks[round(index * (count - 1) / (len(sentences) - 1))].append(sentence)
    return chunks


def short_title(sentence: str, fallback: str) -> str:
    sentence = re.sub(r"^[【\[][^】\]]+[】\]]\s*", "", sentence)
    sentence = re.sub(r"^(?:第\d+回|章|節)\s*", "", sentence)
    sentence = sentence.strip(" ・•")
    if not sentence:
        return fallback
    if len(sentence) <= 24:
        return sentence
    return sentence[:24].rstrip("、。") + "…"


def fallback_summary(chunk: list[str], slide_number: int) -> tuple[str, list[str]]:
    if not chunk:
        return f"要約 {slide_number}", ["元資料に該当する文章が見つからなかった。"]
    title = short_title(chunk[0], f"要約 {slide_number}")
    bullets = []
    for sentence in chunk[:5]:
        sentence = re.sub(r"\s+", " ", sentence).strip()
        if len(sentence) > 105:
            sentence = sentence[:105].rstrip("、。") + "…"
        bullets.append(sentence)
    return title, bullets or ["元資料の内容を確認してください。"]


def api_request(payload: dict[str, object]) -> dict[str, object]:
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY が未設定")
    base_url = os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1").rstrip("/")
    model = os.getenv("OPENAI_MODEL", "gpt-4o-mini")
    body = json.dumps(
        {
            "model": model,
            "messages": payload["messages"],
            "temperature": 0.2,
            "response_format": {"type": "json_object"},
        },
        ensure_ascii=False,
    ).encode("utf-8")
    request = urllib.request.Request(
        f"{base_url}/chat/completions",
        data=body,
        headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=90) as response:
        return json.loads(response.read().decode("utf-8"))


def llm_summary(chunk: list[str], slide_number: int) -> tuple[str, list[str]]:
    source = "\n".join(chunk[:8])
    prompt = (
        "次の講義資料の抜粋を日本語で要約してください。"
        "JSONオブジェクトで {'title':'24文字以内の見出し','bullets':['箇条書き1','箇条書き2','箇条書き3']} "
        "を返してください。箇条書きは各70文字以内、重要な定義・目的・手順・注意点を優先してください。"
    )
    try:
        data = api_request(
            {
                "messages": [
                    {"role": "system", "content": prompt},
                    {"role": "user", "content": source},
                ]
            }
        )
        parsed = json.loads(data["choices"][0]["message"]["content"])
        title = str(parsed.get("title", "")).strip() or f"要約 {slide_number}"
        bullets = [str(x).strip() for x in parsed.get("bullets", []) if str(x).strip()]
        if bullets:
            return title[:24], bullets[:5]
    except (KeyError, IndexError, json.JSONDecodeError, urllib.error.URLError,
            RuntimeError, OSError):
        pass
    return fallback_summary(chunk, slide_number)


def remove_existing_slides(prs: Presentation) -> None:
    for slide_id in list(prs.slides._sldIdLst):
        prs.part.drop_rel(slide_id.rId)
        prs.slides._sldIdLst.remove(slide_id)


def set_placeholder_text(slide, placeholder_type: PP_PLACEHOLDER, text: str) -> None:
    for shape in slide.shapes:
        if shape.is_placeholder and shape.placeholder_format.type == placeholder_type:
            shape.text_frame.text = text
            return


def add_title_slide(prs: Presentation, title: str, subtitle: str) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    set_placeholder_text(slide, PP_PLACEHOLDER.CENTER_TITLE, title)
    set_placeholder_text(slide, PP_PLACEHOLDER.SUBTITLE, subtitle)


def add_summary_slide(prs: Presentation, title: str, bullets: Iterable[str]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[3])
    set_placeholder_text(slide, PP_PLACEHOLDER.TITLE, title)
    for shape in slide.shapes:
        if shape.is_placeholder and shape.placeholder_format.type == PP_PLACEHOLDER.BODY:
            tf = shape.text_frame
            tf.clear()
            for index, bullet in enumerate(bullets):
                paragraph = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
                paragraph.text = bullet
                paragraph.level = 0
            return


def generate(root: Path, target: str, slides_count: int,
             template_path: Path, use_llm: bool) -> Path:
    if target not in TARGET_FOLDERS:
        raise ValueError(f"--target は {', '.join(TARGET_FOLDERS)}")
    if slides_count < 2:
        raise ValueError("--slides は 2以上")
    folder = root / TARGET_FOLDERS[target]
    output_dir = root / "output"
    output_dir.mkdir(parents=True, exist_ok=True)
    text, pdf_paths = extract_folder_text(folder)
    sentences = split_sentences(text)
    if len(sentences) < slides_count - 1:
        raise RuntimeError(f"文章が少なすぎます: {len(sentences)}文")
    chunks = distribute(sentences, slides_count - 1)
    summaries = [
        llm_summary(chunk, index) if use_llm else fallback_summary(chunk, index)
        for index, chunk in enumerate(chunks, 1)
    ]
    prs = Presentation(template_path)
    remove_existing_slides(prs)
    add_title_slide(
        prs,
        f"{TARGET_FOLDERS[target]} 要約",
        "講義資料・演習資料・宿題資料から自動要約\n"
        f"元PDF: {len(pdf_paths)}件 / 生成スライド: {slides_count}枚",
    )
    for slide_number, (title, bullets) in enumerate(summaries, 2):
        add_summary_slide(prs, f"{slide_number - 1}. {title}", bullets)
    output_path = output_dir / f"{TARGET_FOLDERS[target]}_要約_{slides_count}枚.pptx"
    prs.save(output_path)
    print(f"出力: {output_path}", file=sys.stderr)
    return output_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Lec03 / Pre01 の PDF を要約し、テンプレートを継承した PPTX を生成"
    )
    script_dir = Path(__file__).resolve().parent
    default_root = script_dir.parent
    parser.add_argument("--root", type=Path, default=default_root)
    parser.add_argument("--target", choices=TARGET_FOLDERS, default="lec03")
    parser.add_argument("--slides", type=int, default=DEFAULT_SLIDES)
    parser.add_argument("--template", type=Path)
    parser.add_argument("--llm", action="store_true",
                        help="OPENAI_API_KEY を使って各スライドをLLM要約")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    root = args.root.resolve()
    template = (args.template.resolve() if args.template else
                root / "template" / "PJT05_スライドテンプレート_目的外利用禁止.pptx")
    if not template.exists():
        raise FileNotFoundError(f"テンプレートがありません: {template}")
    try:
        generate(root, args.target, args.slides, template, args.llm)
    except Exception as exc:
        print(f"エラー: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
