import json
import os
import re
import textwrap
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import List, Tuple
from zoneinfo import ZoneInfo
from zipfile import ZipFile

from dotenv import load_dotenv
from flask import Flask, jsonify, request, send_from_directory
from openai import OpenAI
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader
from pptx import Presentation

BASE_DIR = Path(__file__).resolve().parent
ENV_PATH = BASE_DIR / ".env"
load_dotenv(ENV_PATH)

APP_NAME = os.getenv("APP_NAME", "Today's Elevator Speech")
MODEL_NAME = os.getenv("OPENAI_MODEL", "gpt-5.4")
COMPANY_STATUS_DIR = Path(os.getenv("COMPANY_STATUS_DIR", str(Path.home() / "Documents/company_status"))).expanduser()
OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", str(BASE_DIR / "data/generated"))).expanduser()
IMAGE_DIR = OUTPUT_DIR / "images"
WORKBOOK_PATH = OUTPUT_DIR / "elevator_speeches.xlsx"
TIMEZONE = ZoneInfo(os.getenv("TIMEZONE", "Asia/Seoul"))
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "")
PORT = int(os.getenv("PORT", "8017"))

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
IMAGE_DIR.mkdir(parents=True, exist_ok=True)

app = Flask(__name__, static_folder="static", static_url_path="/static")
_last_openai_status = {"state": "yellow", "message": "Configured. Validation will happen on the first generation."}


@dataclass
class SourceDocument:
    name: str
    modified_at: str
    text: str


def now_local() -> datetime:
    return datetime.now(TIMEZONE)


def safe_excerpt(text: str, limit: int = 900) -> str:
    compact = re.sub(r"\s+", " ", text).strip()
    return compact[:limit]


def get_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        "/System/Library/Fonts/AppleSDGothicNeo.ttc",
        "/System/Library/Fonts/Supplemental/AppleGothic.ttf",
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            index = 1 if bold and path.endswith(".ttc") else 0
            try:
                return ImageFont.truetype(path, size=size, index=index)
            except Exception:
                try:
                    return ImageFont.truetype(path, size=size)
                except Exception:
                    continue
    return ImageFont.load_default()


def extract_text_from_txt(path: Path) -> str:
    return path.read_text(encoding="utf-8", errors="ignore")


def extract_text_from_pdf(path: Path) -> str:
    reader = PdfReader(str(path))
    parts = []
    for page in reader.pages[:20]:
        parts.append(page.extract_text() or "")
    return "\n".join(parts)


def extract_text_from_pptx(path: Path) -> str:
    presentation = Presentation(str(path))
    parts = []
    for slide in presentation.slides:
        slide_text = []
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                slide_text.append(shape.text)
        if slide_text:
            parts.append(" ".join(slide_text))
    return "\n".join(parts)


def extract_text_from_docx(path: Path) -> str:
    with ZipFile(path) as archive:
        xml = archive.read("word/document.xml").decode("utf-8", errors="ignore")
    chunks = re.findall(r"<w:t[^>]*>(.*?)</w:t>", xml)
    return " ".join(chunks)


def extract_text_from_file(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix in {".txt", ".md", ".csv", ".json", ".yaml", ".yml"}:
        return extract_text_from_txt(path)
    if suffix == ".pdf":
        return extract_text_from_pdf(path)
    if suffix == ".pptx":
        return extract_text_from_pptx(path)
    if suffix == ".docx":
        return extract_text_from_docx(path)
    return ""


def collect_company_documents() -> List[SourceDocument]:
    if not COMPANY_STATUS_DIR.exists():
        return []

    docs = []
    supported = {".txt", ".md", ".csv", ".json", ".yaml", ".yml", ".pdf", ".pptx", ".docx"}
    for path in sorted(COMPANY_STATUS_DIR.iterdir(), key=lambda item: item.stat().st_mtime, reverse=True):
        if not path.is_file() or path.suffix.lower() not in supported:
            continue
        try:
            text = safe_excerpt(extract_text_from_file(path), limit=9000)
        except Exception as exc:
            text = f"[Could not read {path.name}: {exc}]"
        docs.append(
            SourceDocument(
                name=path.name,
                modified_at=datetime.fromtimestamp(path.stat().st_mtime, tz=TIMEZONE).strftime("%Y-%m-%d %H:%M"),
                text=text,
            )
        )
    return docs


def build_prompt(pasted_text: str, docs: List[SourceDocument]) -> str:
    doc_sections = []
    for doc in docs[:10]:
        doc_sections.append(f"[파일명] {doc.name}\n[수정시각] {doc.modified_at}\n[내용]\n{doc.text}")

    return f"""
당신은 투자자 또는 잠재 고객을 대상으로 1분 엘리베이터 스피치를 만드는 한국어 전략 커뮤니케이터입니다.

목표:
- 아래의 pasted text와 회사 자료를 함께 읽고 최신 회사 상황을 3문장으로 요약합니다.
- 정확히 3문장만 출력합니다.
- 1문장째는 Wow: 듣자마자 관심을 끌 핵심 임팩트
- 2문장째는 Now: 지금 회사가 어디에 와 있는지, 무엇이 진행 중인지
- 3문장째는 How: 앞의 Wow와 Now를 가능하게 만든 실행 방식 또는 경쟁우위
- 세 문장을 합쳐 1분 안에 말할 수 있어야 합니다.
- 군더더기 없이 짧고 강하게 씁니다.
- 가능하면 핵심 숫자, 성과, 규모를 포함합니다.
- 과장하지 말고, 자료에 없는 사실은 만들지 마세요.
- 문체는 자신감 있고 신뢰감 있게, 그러나 과장 광고처럼 쓰지 마세요.
- 결과는 반드시 JSON 한 객체로만 출력하세요.

JSON 스키마:
{{
  "wow": "첫 번째 문장",
  "now": "두 번째 문장",
  "how": "세 번째 문장"
}}

[Pasted Text]
{pasted_text.strip() or '(없음)'}

[Company Files]
{chr(10).join(doc_sections) if doc_sections else '(읽을 수 있는 회사 자료 없음)'}
""".strip()


def extract_json_object(text: str) -> dict:
    match = re.search(r"\{.*\}", text, re.DOTALL)
    if not match:
        raise ValueError("JSON object not found in model response.")
    return json.loads(match.group(0))


def summarize_speech(pasted_text: str, docs: List[SourceDocument]) -> Tuple[dict, str]:
    global _last_openai_status
    client = OpenAI(api_key=OPENAI_API_KEY)
    response = client.responses.create(
        model=MODEL_NAME,
        input=[
            {
                "role": "system",
                "content": [
                    {
                        "type": "input_text",
                        "text": "Return only the requested JSON object. Keep Korean natural and concise.",
                    }
                ],
            },
            {
                "role": "user",
                "content": [{"type": "input_text", "text": build_prompt(pasted_text, docs)}],
            },
        ],
        max_output_tokens=400,
    )
    raw_text = response.output_text.strip()
    payload = extract_json_object(raw_text)
    result = {
        "wow": payload["wow"].strip(),
        "now": payload["now"].strip(),
        "how": payload["how"].strip(),
    }
    _last_openai_status = {"state": "green", "message": f"{MODEL_NAME} responded successfully."}
    combined = " ".join([result["wow"], result["now"], result["how"]])
    return result, combined


def fit_wrapped_text(draw: ImageDraw.ImageDraw, text: str, font_path_size: int, max_width: int, max_lines: int) -> Tuple[ImageFont.FreeTypeFont, List[str]]:
    size = font_path_size
    while size >= 42:
        font = get_font(size, bold=False)
        words = text.split()
        lines = []
        current = ""
        for word in words:
            candidate = f"{current} {word}".strip()
            if draw.textbbox((0, 0), candidate, font=font)[2] <= max_width:
                current = candidate
            else:
                if current:
                    lines.append(current)
                current = word
        if current:
            lines.append(current)
        if len(lines) <= max_lines:
            return font, lines
        size -= 4
    fallback = get_font(42, bold=False)
    return fallback, textwrap.wrap(text, width=20)


def create_lock_screen_image(segments: dict) -> Path:
    width, height = 1290, 2769
    image = Image.new("RGB", (width, height), color=(7, 18, 33))
    draw = ImageDraw.Draw(image)

    title_font = get_font(92, bold=True)
    label_font = get_font(44, bold=True)
    footer_font = get_font(30)

    margin_x = 108
    top = 170
    section_gap = 110
    line_gap = 20
    text_width = width - (margin_x * 2)

    draw.text((margin_x, top), APP_NAME, font=title_font, fill=(255, 255, 255))
    top += 180

    sections = [
        ("WOW", segments["wow"]),
        ("NOW", segments["now"]),
        ("HOW", segments["how"]),
    ]

    for label, sentence in sections:
        draw.text((margin_x, top), label, font=label_font, fill=(145, 170, 205))
        top += 78
        body_font, wrapped = fit_wrapped_text(draw, sentence, 74, text_width, 5)
        for line in wrapped:
            draw.text((margin_x, top), line, font=body_font, fill=(255, 255, 255))
            bbox = draw.textbbox((margin_x, top), line, font=body_font)
            top += (bbox[3] - bbox[1]) + line_gap
        top += section_gap

    updated = now_local().strftime("Updated %Y-%m-%d %H:%M %Z")
    footer_y = height - 140
    draw.text((margin_x, footer_y), updated, font=footer_font, fill=(173, 184, 201))

    filename = f"elevator_speech_{now_local().strftime('%Y%m%d_%H%M%S')}.png"
    output_path = IMAGE_DIR / filename
    image.save(output_path)
    return output_path


def ensure_workbook() -> None:
    if WORKBOOK_PATH.exists():
        return
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Speeches"
    sheet.append([
        "generated_at",
        "wow",
        "now",
        "how",
        "combined",
        "pasted_text",
        "source_files",
        "image_path",
    ])
    workbook.save(WORKBOOK_PATH)


def append_to_workbook(segments: dict, combined: str, pasted_text: str, docs: List[SourceDocument], image_path: Path) -> None:
    ensure_workbook()
    workbook = load_workbook(WORKBOOK_PATH)
    sheet = workbook["Speeches"]
    sheet.append([
        now_local().isoformat(timespec="seconds"),
        segments["wow"],
        segments["now"],
        segments["how"],
        combined,
        pasted_text.strip(),
        ", ".join(doc.name for doc in docs),
        str(image_path),
    ])
    workbook.save(WORKBOOK_PATH)


def check_env_status() -> List[dict]:
    company_files = collect_company_documents()
    workbook_ready = WORKBOOK_PATH.exists() or os.access(OUTPUT_DIR, os.W_OK)
    statuses = [
        {
            "label": ".env",
            "state": "green" if ENV_PATH.exists() else "red",
            "message": "Environment file loaded." if ENV_PATH.exists() else ".env file is missing.",
        },
        {
            "label": "OPENAI_API_KEY",
            "state": "green" if OPENAI_API_KEY.startswith("sk-") else "red",
            "message": "API key is configured." if OPENAI_API_KEY.startswith("sk-") else "OpenAI API key is missing or malformed.",
        },
        {
            "label": MODEL_NAME,
            "state": _last_openai_status["state"],
            "message": _last_openai_status["message"],
        },
        {
            "label": "company_status",
            "state": "green" if company_files else "yellow",
            "message": f"{len(company_files)} readable file(s) found in {COMPANY_STATUS_DIR}." if company_files else f"No readable files found in {COMPANY_STATUS_DIR}.",
        },
        {
            "label": "storage",
            "state": "green" if workbook_ready else "red",
            "message": "Spreadsheet and image output path is writable." if workbook_ready else "Output directory is not writable.",
        },
    ]
    return statuses


@app.get("/")
def index():
    return send_from_directory("static", "index.html")


@app.get("/api/health")
def health():
    return jsonify(
        {
            "appName": APP_NAME,
            "model": MODEL_NAME,
            "companyStatusDir": str(COMPANY_STATUS_DIR),
            "outputDir": str(OUTPUT_DIR),
            "statuses": check_env_status(),
        }
    )


@app.post("/api/generate")
def generate():
    global _last_openai_status
    payload = request.get_json(silent=True) or {}
    pasted_text = (payload.get("pastedText") or "").strip()
    docs = collect_company_documents()

    if not pasted_text and not docs:
        return jsonify({"error": "Paste some text or add readable files to company_status first."}), 400

    try:
        segments, combined = summarize_speech(pasted_text, docs)
    except Exception as exc:
        _last_openai_status = {"state": "red", "message": f"OpenAI request failed: {exc}"}
        return jsonify({"error": f"Failed to generate summary: {exc}", "statuses": check_env_status()}), 500

    image_path = create_lock_screen_image(segments)
    append_to_workbook(segments, combined, pasted_text, docs, image_path)

    return jsonify(
        {
            "appName": APP_NAME,
            "segments": segments,
            "combined": combined,
            "generatedAt": now_local().strftime("%Y-%m-%d %H:%M:%S %Z"),
            "sourceFiles": [{"name": doc.name, "modifiedAt": doc.modified_at} for doc in docs],
            "imagePath": str(image_path),
            "imageUrl": f"/api/images/{image_path.name}",
            "spreadsheetPath": str(WORKBOOK_PATH),
            "statuses": check_env_status(),
        }
    )


@app.get("/api/images/<path:filename>")
def get_image(filename: str):
    return send_from_directory(IMAGE_DIR, filename)


if __name__ == "__main__":
    try:
        from waitress import serve

        serve(app, host="0.0.0.0", port=PORT)
    except Exception:
        app.run(host="0.0.0.0", port=PORT, debug=True)
