import os
import base64
import json
import re
import shutil
import tempfile
import uuid
from io import BytesIO
from pathlib import Path

import openpyxl
import pymupdf
from flask import Flask, render_template, jsonify, request, send_file

from dotenv import load_dotenv
load_dotenv()

app = Flask(__name__)

OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY")
BASE_DIR = Path(__file__).parent
UPLOAD_DIR = BASE_DIR / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)

sessions = {}


def get_session(session_id: str):
    return sessions.get(session_id)


def parse_excel(xlsx_path: Path):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.active

    instructor = ""
    for row in ws.iter_rows(min_row=35, max_row=40, values_only=True):
        for cell in row:
            if cell and isinstance(cell, str) and "작성자" in cell:
                instructor = cell.replace("작성자", "").replace(":", "").replace("(인)", "").strip()
                instructor = re.sub(r"\s+", " ", instructor)

    items = []
    for row_num in range(11, 31):
        item_no = ws.cell(row=row_num, column=2).value
        description = ws.cell(row=row_num, column=4).value
        amount = ws.cell(row=row_num, column=10).value

        if item_no and description and amount:
            date_str = ""
            date_cell = ws.cell(row=row_num, column=3).value
            if date_cell:
                import datetime
                if isinstance(date_cell, datetime.datetime):
                    date_str = date_cell.strftime("%Y%m%d")
                elif isinstance(date_cell, str):
                    dm = re.search(r"(\d{4})[.\-/]?(\d{2})[.\-/]?(\d{2})", date_cell)
                    if dm:
                        date_str = dm.group(1) + dm.group(2) + dm.group(3)
            if not date_str:
                dm = re.match(r"(\d{8})", str(description))
                if dm:
                    date_str = dm.group(1)
            items.append({
                "no": item_no,
                "description": description,
                "amount": int(amount) if amount else 0,
                "date": date_str,
                "status": "pending",
                "ai_result": None,
            })

    wb.close()
    return instructor, items


def image_to_base64(file_path: str) -> str:
    ext = Path(file_path).suffix.lower()
    if ext == ".pdf":
        doc = pymupdf.open(file_path)
        page = doc[0]
        pix = page.get_pixmap(dpi=300)
        img_bytes = pix.tobytes("png")
        doc.close()
        return base64.b64encode(img_bytes).decode("utf-8")
    else:
        with open(file_path, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")


def extract_receipt_amount(file_path: str):
    import openai

    client = openai.OpenAI(api_key=OPENAI_API_KEY)
    img_b64 = image_to_base64(file_path)

    prompt = """이 영수증/증빙 이미지에서 다음 정보를 JSON으로 추출해주세요:
- "유형": 영수증 종류 (예: "KTX", "택시", "숙박", "교통비", "통행료", "기타")
- "금액": 최종 실결제 금액 (숫자만, 원 단위)
- "날짜": 이용/결제 날짜 (YYYYMMDD 형식, 예: "20261119")
- "상세": 간단한 설명 (출발지→도착지, 숙소명 등)

중요 규칙:
1. "금액"은 반드시 최종 실결제 금액이어야 합니다. 부가세 포함 총액이 아닌 실결제액, 할인 후 금액을 추출하세요.
2. 여러 금액이 보이면: 합계/총액/결제금액/카드승인금액 > 개별항목금액. "합계"나 "총"이 붙은 금액을 선택하세요.
3. 네이버 지도 캡처의 경우: "연료비" 항목의 금액을 추출하세요 (통행료 아님).
4. 날짜를 반드시 YYYYMMDD 8자리로 통일하세요. 예: 2026.11.19 → "20261119", 26/11/19 → "20261119"

JSON만 반환해주세요."""

    response = client.chat.completions.create(
        model="gpt-4o",
        messages=[{
            "role": "user",
            "content": [
                {"type": "text", "text": prompt},
                {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{img_b64}"}},
            ],
        }],
        max_tokens=500,
    )

    result_text = response.choices[0].message.content.strip()
    if result_text.startswith("```"):
        result_text = re.sub(r"^```(?:json)?\n?", "", result_text)
        result_text = re.sub(r"\n?```$", "", result_text)

    try:
        return json.loads(result_text)
    except json.JSONDecodeError:
        return {"error": "파싱 실패", "raw": result_text, "금액": 0}


def verify_with_openai(file_path: str, expected_amount: int, description: str):
    import openai

    client = openai.OpenAI(api_key=OPENAI_API_KEY)
    img_b64 = image_to_base64(file_path)

    desc_lower = description.lower()

    if "교통비" in description:
        prompt = f"""이 이미지는 네이버 지도 경로 검색 캡처입니다.
다음 정보를 JSON으로 추출해주세요:
- "유형": "교통비"
- "출발지": 출발지 이름
- "도착지": 도착지 이름
- "거리": 거리 (km)
- "연료비": 연료비 금액 (숫자만, 원 단위)
- "통행료": 통행료 금액 (숫자만, 원 단위. 없으면 0)

예상 금액은 {expected_amount:,}원입니다.
연료비가 예상 금액과 일치하면 "match": true, 아니면 "match": false로 표시해주세요.
금액을 확실히 읽을 수 없으면 "confidence": "low", 확실하면 "confidence": "high"로 표시해주세요.

JSON만 반환해주세요. 다른 텍스트 없이."""
    elif "통행료" in description:
        prompt = f"""이 이미지는 통행료 영수증/내역서입니다.
다음 정보를 JSON으로 추출해주세요:
- "유형": "통행료"
- "통행료_총액": 총 통행료 금액 (숫자만, 원 단위)
- "날짜": 통행 날짜 (있다면)
- "구간": 통행 구간 정보 (있다면)
- "상세내역": 개별 통행료 항목들의 배열 (각 항목은 {{"구간": "...", "금액": 숫자}})

예상 금액은 {expected_amount:,}원입니다.
통행료 총액이 예상 금액과 일치하면 "match": true, 아니면 "match": false로 표시해주세요.
금액을 확실히 읽을 수 없으면 "confidence": "low", 확실하면 "confidence": "high"로 표시해주세요.

JSON만 반환해주세요. 다른 텍스트 없이."""
    elif "ktx" in desc_lower or "기차" in description or "열차" in description:
        prompt = f"""이 이미지는 KTX/기차 승차권 영수증입니다.
다음 정보를 JSON으로 추출해주세요:
- "유형": "KTX"
- "출발역": 출발역 이름
- "도착역": 도착역 이름
- "열차정보": 열차명과 번호 (예: KTX-산천 667)
- "이용일자": 이용 날짜
- "금액": 결제 금액 (숫자만, 원 단위)

예상 금액은 {expected_amount:,}원입니다.
결제 금액이 예상 금액과 일치하면 "match": true, 아니면 "match": false로 표시해주세요.
금액을 확실히 읽을 수 없으면 "confidence": "low", 확실하면 "confidence": "high"로 표시해주세요.

JSON만 반환해주세요. 다른 텍스트 없이."""
    elif "택시" in description:
        prompt = f"""이 이미지는 택시 이용 영수증입니다.
다음 정보를 JSON으로 추출해주세요:
- "유형": "택시"
- "출발지": 출발지
- "도착지": 도착지
- "운행시간": 운행 시간
- "이용일자": 이용 날짜
- "금액": 결제 금액 (숫자만, 원 단위)

예상 금액은 {expected_amount:,}원입니다.
결제 금액이 예상 금액과 일치하면 "match": true, 아니면 "match": false로 표시해주세요.
금액을 확실히 읽을 수 없으면 "confidence": "low", 확실하면 "confidence": "high"로 표시해주세요.

JSON만 반환해주세요. 다른 텍스트 없이."""
    elif "숙박" in description or "호텔" in description:
        prompt = f"""이 이미지는 숙박/호텔 영수증입니다.
다음 정보를 JSON으로 추출해주세요:
- "유형": "숙박"
- "숙소명": 숙소 이름
- "체크인": 체크인 날짜
- "체크아웃": 체크아웃 날짜
- "숙박일수": 몇 박인지
- "금액": 총 결제 금액 (숫자만, 원 단위)

예상 금액은 {expected_amount:,}원입니다.
결제 금액이 예상 금액과 일치하면 "match": true, 아니면 "match": false로 표시해주세요.
금액을 확실히 읽을 수 없으면 "confidence": "low", 확실하면 "confidence": "high"로 표시해주세요.

JSON만 반환해주세요. 다른 텍스트 없이."""
    else:
        prompt = f"""이 영수증/증빙 이미지에서 금액 정보를 추출해주세요.
JSON으로 반환: {{"유형": "기타", "금액": 숫자, "내용": "설명", "match": true/false, "confidence": "high"/"low"}}
예상 금액: {expected_amount:,}원
JSON만 반환해주세요."""

    response = client.chat.completions.create(
        model="gpt-4o",
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/png;base64,{img_b64}",
                        },
                    },
                ],
            }
        ],
        max_tokens=1000,
    )

    result_text = response.choices[0].message.content.strip()
    if result_text.startswith("```"):
        result_text = re.sub(r"^```(?:json)?\n?", "", result_text)
        result_text = re.sub(r"\n?```$", "", result_text)

    try:
        return json.loads(result_text)
    except json.JSONDecodeError:
        return {"error": "JSON 파싱 실패", "raw": result_text, "match": False, "confidence": "low"}


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/check-key")
def check_key():
    return jsonify({"has_key": bool(OPENAI_API_KEY)})


@app.route("/api/set-key", methods=["POST"])
def set_key():
    global OPENAI_API_KEY
    data = request.json
    OPENAI_API_KEY = data.get("key", "").strip()
    if not OPENAI_API_KEY:
        return jsonify({"ok": False, "error": "API 키가 비어있습니다"}), 400
    return jsonify({"ok": True})


@app.route("/api/upload", methods=["POST"])
def upload_files():
    xlsx_file = request.files.get("xlsx")
    if not xlsx_file:
        return jsonify({"ok": False, "error": "엑셀 파일을 선택해주세요"}), 400

    session_id = str(uuid.uuid4())[:8]
    session_dir = UPLOAD_DIR / session_id
    session_dir.mkdir(parents=True, exist_ok=True)
    receipt_dir = session_dir / "receipts"
    receipt_dir.mkdir(exist_ok=True)

    xlsx_path = session_dir / xlsx_file.filename
    xlsx_file.save(str(xlsx_path))

    receipt_files = request.files.getlist("receipts")
    saved_receipts = {}
    for f in receipt_files:
        fname = Path(f.filename).name
        fpath = receipt_dir / fname
        f.save(str(fpath))
        stem = Path(fname).stem
        saved_receipts[stem] = {
            "path": str(fpath),
            "name": fname,
            "ext": Path(fname).suffix.lower(),
        }

    instructor, items = parse_excel(xlsx_path)

    all_receipts = sorted(saved_receipts.keys())
    all_receipt_names = [saved_receipts[s]["name"] for s in all_receipts]

    def extract_category(text):
        m = re.match(r'([가-힣A-Za-z]+)', text.strip())
        return m.group(1) if m else ""

    receipt_by_cat = {}
    for stem in all_receipts:
        cat = extract_category(stem)
        if cat:
            receipt_by_cat.setdefault(cat, []).append(saved_receipts[stem])

    used_files = set()
    for item in items:
        desc = item["description"]
        if desc in saved_receipts:
            item["has_receipt"] = True
            item["receipt_file"] = saved_receipts[desc]["name"]
            item["receipt_ext"] = saved_receipts[desc]["ext"]
            used_files.add(desc)
        else:
            cat = extract_category(desc)
            if cat in receipt_by_cat and receipt_by_cat[cat]:
                info = receipt_by_cat[cat].pop(0)
                item["has_receipt"] = True
                item["receipt_file"] = info["name"]
                item["receipt_ext"] = info["ext"]
                used_files.add(Path(info["name"]).stem)
            else:
                item["has_receipt"] = False
                item["receipt_file"] = None
                item["receipt_ext"] = None

    leftover = [saved_receipts[s] for s in all_receipts if s not in used_files]
    for item in items:
        if not item["has_receipt"] and leftover:
            info = leftover.pop(0)
            item["has_receipt"] = True
            item["receipt_file"] = info["name"]
            item["receipt_ext"] = info["ext"]

    sessions[session_id] = {
        "xlsx_path": str(xlsx_path),
        "receipt_dir": str(receipt_dir),
        "instructor": instructor,
        "items": items,
        "all_receipts": all_receipt_names,
    }

    return jsonify({
        "ok": True,
        "session_id": session_id,
        "instructor": instructor,
        "xlsx_name": xlsx_file.filename,
        "items": items,
        "total_amount": sum(i["amount"] for i in items),
        "receipt_count": len(saved_receipts),
        "all_receipts": all_receipt_names,
    })


@app.route("/api/receipt/<session_id>/<path:filename>")
def get_receipt(session_id, filename):
    session = get_session(session_id)
    if not session:
        return "Session not found", 404

    file_path = Path(session["receipt_dir"]) / filename
    if not file_path.exists():
        return "Not found", 404

    ext = file_path.suffix.lower()
    if ext == ".pdf":
        doc = pymupdf.open(str(file_path))
        page = doc[0]
        pix = page.get_pixmap(dpi=300)
        img_bytes = pix.tobytes("png")
        doc.close()
        return send_file(BytesIO(img_bytes), mimetype="image/png")
    else:
        return send_file(str(file_path))


@app.route("/api/extract-receipt", methods=["POST"])
def extract_receipt():
    if not OPENAI_API_KEY:
        return jsonify({"ok": False, "error": "API 키 필요"}), 400

    data = request.json
    session_id = data.get("session_id")
    filename = data.get("filename")

    session = get_session(session_id)
    if not session:
        return jsonify({"ok": False, "error": "세션 없음"}), 404

    file_path = Path(session["receipt_dir"]) / filename
    if not file_path.exists():
        return jsonify({"ok": False, "error": f"파일 없음: {filename}"}), 404

    try:
        result = extract_receipt_amount(str(file_path))
        return jsonify({"ok": True, "result": result, "filename": filename})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/verify-item", methods=["POST"])
def verify_item():
    if not OPENAI_API_KEY:
        return jsonify({"ok": False, "error": "OpenAI API 키를 먼저 설정해주세요"}), 400

    data = request.json
    session_id = data.get("session_id")
    filename = data.get("filename")
    amount = data.get("amount")
    description = data.get("description")

    session = get_session(session_id)
    if not session:
        return jsonify({"ok": False, "error": "세션을 찾을 수 없습니다. 파일을 다시 업로드해주세요."}), 404

    file_path = Path(session["receipt_dir"]) / filename
    if not file_path.exists():
        return jsonify({"ok": False, "error": f"파일을 찾을 수 없습니다: {filename}"}), 404

    try:
        result = verify_with_openai(str(file_path), amount, description)
        return jsonify({"ok": True, "result": result})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/download-xlsx/<session_id>")
def download_xlsx(session_id):
    session = get_session(session_id)
    if not session:
        return "Session not found", 404

    xlsx_path = Path(session["xlsx_path"])
    if not xlsx_path.exists():
        return "File not found", 404

    name = request.args.get("name", xlsx_path.stem)
    return send_file(
        str(xlsx_path),
        as_attachment=True,
        download_name=f"{name}.xlsx",
    )


@app.route("/api/download-receipts/<session_id>")
def download_receipts(session_id):
    import zipfile

    session = get_session(session_id)
    if not session:
        return "Session not found", 404

    receipt_dir = Path(session["receipt_dir"])
    if not receipt_dir.exists():
        return "Folder not found", 404

    folder_name = request.args.get("name", "증빙")

    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in sorted(receipt_dir.iterdir()):
            if f.is_file():
                zf.write(str(f), f"{folder_name}/{f.name}")
    buf.seek(0)

    return send_file(
        buf,
        as_attachment=True,
        download_name=f"{folder_name}.zip",
        mimetype="application/zip",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
