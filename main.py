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
import mt_to_omml

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
MAX_UPLOAD_BYTES = 15 * 1024 * 1024
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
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


def _in_fallback(elem) -> bool:
    return any(a.tag == f"{{{MC_NS}}}Fallback" for a in elem.iterancestors())


def quick_inspect(path: Path) -> dict:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    omml_count = 0
    mt_count = 0
    eq3_count = 0
    with zipfile.ZipFile(path, "r") as zf:
        for info in zf.infolist():
            if not TARGET_XML_RE.match(info.filename):
                continue
            try:
                root = etree.fromstring(zf.read(info.filename), parser=parser)
            except etree.XMLSyntaxError:
                continue
            omml_count += sum(1 for om in root.iter(f"{{{M_NS}}}oMath") if not _in_fallback(om))
            for ole in root.iter(f"{{{O_NS}}}OLEObject"):
                pid = (ole.get("ProgID") or "").lower()
                if pid == "equation.3":
                    eq3_count += 1
                    mt_count += 1
                elif pid.startswith("equation.") or "mathtype" in pid:
                    mt_count += 1
    return {"omml": omml_count, "mt": mt_count, "eq3": eq3_count}


async def _save_upload(file: UploadFile, dst: Path) -> None:
    size = 0
    with dst.open("wb") as f:
        while chunk := await file.read(1024 * 1024):
            size += len(chunk)
            if size > MAX_UPLOAD_BYTES:
                raise HTTPException(status_code=413, detail="File vượt quá giới hạn 15 MB.")
            f.write(chunk)


@app.get("/health")
def health_check():
    return {
        "status": "ok",
        "engine": "mt_engine_v5",
        "features": ["omml_to_mathtype", "mathtype_to_omml"],
    }


@app.get("/api/check-tool")
def check_tool():
    return {"found": True, "engine": "mt_engine_v5 (Word Equation <-> MathType)"}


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

    tmp_dir = Path(tempfile.mkdtemp(prefix="mt_to_mt_"))
    in_path = tmp_dir / f"{uuid.uuid4().hex}_in.docx"
    out_path = tmp_dir / f"{uuid.uuid4().hex}_out.docx"

    try:
        await _save_upload(file, in_path)

        if not is_valid_docx(in_path):
            raise HTTPException(status_code=400, detail="File .docx không hợp lệ hoặc bị hỏng.")

        before = quick_inspect(in_path)
        if before["omml"] == 0:
            cleanup_dir(tmp_dir)
            if before["mt"] > 0:
                detail = (
                    f"File này đang chứa {before['mt']} công thức MathType (không có công thức Word Equation). "
                    "Hãy chuyển sang tab \"MathType → Word\" nếu bạn muốn đổi ngược lại."
                )
            else:
                detail = (
                    "Không tìm thấy công thức Word Equation nào trong file. "
                    "Nếu công thức là ảnh chụp, chữ gõ thường hoặc mã LaTeX thì công cụ không thể chuyển đổi."
                )
            return JSONResponse(status_code=422, content={"detail": detail, "before": before})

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
                "X-Failed": str(stats["errors"]),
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


@app.post("/api/convert-to-omml")
async def convert_mathtype_to_word(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
):
    orig_name = file.filename or "tailieu.docx"
    if not orig_name.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file Word đuôi .docx.")

    tmp_dir = Path(tempfile.mkdtemp(prefix="mt_to_omml_"))
    in_path = tmp_dir / f"{uuid.uuid4().hex}_in.docx"
    out_path = tmp_dir / f"{uuid.uuid4().hex}_out.docx"

    try:
        await _save_upload(file, in_path)

        if not is_valid_docx(in_path):
            raise HTTPException(status_code=400, detail="File .docx không hợp lệ hoặc bị hỏng.")

        before = quick_inspect(in_path)
        if before["mt"] == 0:
            cleanup_dir(tmp_dir)
            if before["omml"] > 0:
                detail = (
                    f"File này đã có sẵn {before['omml']} công thức Word Equation (không có công thức MathType). "
                    "Hãy chuyển sang tab \"Word → MathType\" nếu bạn muốn đổi sang MathType."
                )
            else:
                detail = (
                    "Không tìm thấy công thức MathType nào trong file. "
                    "Nếu công thức là ảnh chụp hoặc chữ gõ thường thì công cụ không thể chuyển đổi."
                )
            return JSONResponse(status_code=422, content={"detail": detail, "before": before})

        stats = mt_to_omml.convert_mathtype_docx(in_path, out_path)
        if stats["omml_added"] <= 0 or not out_path.exists():
            cleanup_dir(tmp_dir)
            return JSONResponse(
                status_code=500,
                content={"detail": f"Không chuyển đổi được công thức MathType nào (lỗi: {stats['errors']})."},
            )

        download_name = Path(orig_name).stem + "_word_equation.docx"
        encoded_name = quote(download_name)
        background_tasks.add_task(cleanup_dir, tmp_dir)

        return FileResponse(
            path=out_path,
            media_type=DOCX_MIME,
            headers={
                "Content-Disposition": f"attachment; filename=\"converted_word_equation.docx\"; filename*=UTF-8''{encoded_name}",
                "X-Mt-Before": str(stats["mt_before"]),
                "X-Omml-Added": str(stats["omml_added"]),
                "X-Failed": str(stats["errors"]),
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
