import re
import shutil
import tempfile
import uuid
import zipfile
from pathlib import Path
from urllib.parse import quote

from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from lxml import etree

import mt_engine

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
MAX_UPLOAD_BYTES = 15 * 1024 * 1024
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"
TARGET_XML_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$",
    re.IGNORECASE,
)


def is_valid_docx(path: Path) -> bool:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            return "word/document.xml" in zf.namelist()
    except zipfile.BadZipFile:
        return False


def cleanup_dir(path: Path) -> None:
    shutil.rmtree(path, ignore_errors=True)


def quick_inspect(path: Path) -> dict:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    omml_count = 0
    eq3_count = 0
    with zipfile.ZipFile(path, "r") as zf:
        for info in zf.infolist():
            if not TARGET_XML_RE.match(info.filename):
                continue
            try:
                root = etree.fromstring(zf.read(info.filename), parser=parser)
            except etree.XMLSyntaxError:
                continue
            omml_count += sum(1 for _ in root.iter(f"{{{M_NS}}}oMath"))
            for ole in root.iter(f"{{{O_NS}}}OLEObject"):
                if ole.get("ProgID", "") == "Equation.3":
                    eq3_count += 1
    return {"omml": omml_count, "eq3": eq3_count}


@app.get("/health")
def health_check():
    return {
        "status": "ok",
        "engine": "mt_engine_v2",
        "text_font": mt_engine.TEXT_FONT,
        "math_font": mt_engine.MATH_SERIF_FONT,
        "dpi": mt_engine.PREVIEW_DPI,
    }


@app.get("/api/check-tool")
def check_tool():
    return {
        "found": True,
        "engine": "mt_engine_v2 (pure Python MTEF v5 + full 4-stream OLE2)",
        "text_font": mt_engine.TEXT_FONT,
        "math_font": mt_engine.MATH_SERIF_FONT,
        "dpi": mt_engine.PREVIEW_DPI,
    }


@app.get("/", response_class=HTMLResponse)
def serve_home():
    return (BASE_DIR / "index.html").read_text(encoding="utf-8")


@app.post("/api/convert")
async def convert_file(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    unwrap_fallback: str = Form("1"),
    force_dsmt4: str = Form("1"),
    font_pt: str = Form("12"),
):
    orig_name = file.filename or "tailieu.docx"
    if not orig_name.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file Word đuôi .docx.")

    try:
        target_pt = int(font_pt)
        if target_pt < 8 or target_pt > 24:
            target_pt = 12
    except ValueError:
        target_pt = 12

    tmp_dir = Path(tempfile.mkdtemp(prefix="mt_v2_"))
    in_path = tmp_dir / f"{uuid.uuid4().hex}_in.docx"
    out_path = tmp_dir / f"{uuid.uuid4().hex}_out.docx"

    try:
        size = 0
        with in_path.open("wb") as f:
            while chunk := await file.read(1024 * 1024):
                size += len(chunk)
                if size > MAX_UPLOAD_BYTES:
                    raise HTTPException(status_code=413, detail="File vượt quá giới hạn 15 MB.")
                f.write(chunk)

        if not is_valid_docx(in_path):
            raise HTTPException(status_code=400, detail="File .docx không hợp lệ hoặc bị hỏng.")

        before = quick_inspect(in_path)
        if before["omml"] == 0:
            cleanup_dir(tmp_dir)
            hint = (
                f"File gốc có {before['eq3']} công thức Equation 3.0 cũ (không phải Word Equation). "
                if before["eq3"] > 0
                else ""
            )
            return JSONResponse(
                status_code=422,
                content={
                    "detail": (
                        f"Không tìm thấy công thức Word (OMML) nào trong file gốc để chuyển đổi. {hint}"
                        "Nếu công thức là ảnh chụp, chữ gõ thường hoặc LaTeX thì công cụ này sẽ không chuyển được."
                    ),
                    "before": before,
                },
            )

        stats = mt_engine.convert_docx(in_path, out_path, font_pt=target_pt)
        if stats["mt_added"] <= 0 or not out_path.exists():
            cleanup_dir(tmp_dir)
            return JSONResponse(
                status_code=500,
                content={"detail": f"Không chuyển đổi được công thức nào (lỗi: {stats['errors']})."},
            )

        download_name = Path(orig_name).stem + "_mathtype.docx"
        encoded_name = quote(download_name)
        background_tasks.add_task(cleanup_dir, tmp_dir)

        return FileResponse(
            path=out_path,
            media_type=DOCX_MIME,
            headers={
                "Content-Disposition": f"attachment; filename=\"converted_mathtype.docx\"; filename*=UTF-8''{encoded_name}",
                "X-Omml-Before": str(stats["omml_before"]),
                "X-Omml-After": "0",
                "X-Mt-Added": str(stats["mt_added"]),
                "X-Unwrapped": str(stats["mt_added"]),
                "X-Images-Added": str(stats["images_added"]),
                "X-Fonts-Patched": str(stats["mt_added"]),
                "X-Font-Pt": str(target_pt),
                "X-Progid-Fixed": "0",
                "X-Progids": "Equation.DSMT4",
            },
        )
    except HTTPException:
        cleanup_dir(tmp_dir)
        raise
    except Exception as exc:
        cleanup_dir(tmp_dir)
        return JSONResponse(status_code=500, content={"detail": f"Lỗi hệ thống: {exc}"})


import compare_tool

compare_tool.register_compare_routes(app)