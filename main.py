import re
import shutil
import tempfile
import uuid
import zipfile
from pathlib import Path
from urllib.parse import quote

from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from lxml import etree

import latex_bridge
import mt_engine
import mt_to_omml
import pdf_to_latex
import tex_to_docx

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
MAX_UPLOAD_BYTES = 15 * 1024 * 1024
MAX_LATEX_CHARS = 2 * 1024 * 1024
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


def _parse_font_pt(raw: str) -> int:
    try:
        pt = int(raw)
        if 8 <= pt <= 24:
            return pt
    except (ValueError, TypeError):
        pass
    return 13


def _parse_optional_font_pt(raw: str) -> int | None:
    s = (raw or "").strip().lower()
    if s in ("", "auto", "default", "none"):
        return None
    try:
        pt = int(s)
        if 8 <= pt <= 24:
            return pt
    except (ValueError, TypeError):
        pass
    return None


def _normalize_target(target: str) -> str:
    t = (target or "mathtype").strip().lower()
    if t in ("word", "word_equation", "word-equation"):
        return "omml"
    return t


def _safe_stem(name: str, default: str = "de_toan") -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n]+', "_", (name or "").strip())
    cleaned = re.sub(r"\.(docx|tex|doc)$", "", cleaned, flags=re.IGNORECASE).strip(" ._")
    return cleaned[:80] or default


def quick_inspect(path: Path) -> dict:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    omml_count = 0
    mt_count = 0
    latex_count = 0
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
                if pid.startswith("equation.") or "mathtype" in pid:
                    mt_count += 1
            latex_count += latex_bridge.count_latex_in_root(root)
    return {"omml": omml_count, "mt": mt_count, "latex": latex_count}


async def _save_upload(file: UploadFile, dst: Path) -> None:
    size = 0
    with dst.open("wb") as f:
        while chunk := await file.read(1024 * 1024):
            size += len(chunk)
            if size > MAX_UPLOAD_BYTES:
                raise HTTPException(status_code=413, detail="File vượt quá giới hạn 15 MB.")
            f.write(chunk)


def _validate_upload_filename(filename: str) -> str:
    low = (filename or "").lower()
    if low.endswith(".doc"):
        raise HTTPException(
            status_code=400,
            detail="Chỉ hỗ trợ file Word .docx hoặc file LaTeX .tex. Với file .doc cũ, hãy mở bằng Word rồi chọn Lưu dạng .docx (Save As → .docx) trước khi tải lên.",
        )
    if low.endswith(".docx"):
        return "docx"
    if low.endswith(".tex"):
        return "tex"
    if low.endswith(".pdf"):
        return "pdf"
    raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file Word (.docx), LaTeX (.tex) hoặc PDF.")


def _read_tex_bytes(raw: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1258", "latin1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _run_latex_text_conversion(latex_text: str, out_path: Path, target: str, font_pt: int, tmp_dir: Path) -> dict:
    """Tao file .docx tu ma LaTeX dan vao (hoac file .tex), sau do xuat Word Equation hoac MathType."""
    if target == "latex":
        raise ValueError("Nội dung đầu vào đã là mã LaTeX. Hãy chọn đích \"MathType\" hoặc \"Word Equation\".")
    if target not in ("mathtype", "omml"):
        raise ValueError("Định dạng đích không hợp lệ.")

    step_omml = tmp_dir / "step_tex_to_omml.docx"
    st_tex = tex_to_docx.latex_source_to_omml_docx(latex_text, step_omml, font_pt=font_pt)

    if target == "omml":
        shutil.copyfile(step_omml, out_path)
        return {"converted": st_tex["omml_added"], "errors": st_tex["errors"]}

    if st_tex["omml_added"] == 0:
        shutil.copyfile(step_omml, out_path)
        return {"converted": 0, "errors": st_tex["errors"]}

    st_mt = mt_engine.convert_docx(step_omml, out_path, font_pt=font_pt)
    return {
        "converted": st_mt["mt_added"],
        "errors": st_tex["errors"] + st_mt["errors"],
    }


def _run_pdf_conversion(data: bytes, out_path: Path, target: str, font_pt: int, tmp_dir: Path) -> dict:
    latex_text = pdf_to_latex.pdf_to_latex(data)
    if target != "latex":
        return _run_latex_text_conversion(latex_text, out_path, target, font_pt, tmp_dir)
    step = tmp_dir / "step_pdf_omml.docx"
    st_tex = tex_to_docx.latex_source_to_omml_docx(latex_text, step, font_pt=font_pt)
    st_ltx = latex_bridge.convert_omml_docx_to_latex(step, out_path)
    return {"converted": st_ltx["latex_added"], "errors": st_tex["errors"] + st_ltx["errors"]}


def _run_conversion(in_path: Path, out_path: Path, target: str, font_pt: int | None, tmp_dir: Path) -> dict:
    """Chuyen doi linh hoat moi file .docx (chua MathType, Word Equation, LaTeX hoac tron lan) sang 1 dich duy nhat."""
    before = quick_inspect(in_path)
    total_found = before["omml"] + before["mt"] + before["latex"]
    if total_found == 0:
        raise ValueError(
            "Không tìm thấy công thức toán nào (MathType, Word Equation hoặc LaTeX $...$) trong file. "
            "Nếu công thức là ảnh chụp hoặc chữ gõ thường thì công cụ không thể chuyển đổi."
        )

    cur_path = in_path
    converted = 0
    errors = 0

    if target == "mathtype":
        if before["omml"] == 0 and before["latex"] == 0:
            raise ValueError(
                f"File này đã là công thức MathType ({before['mt']} công thức). "
                "Hãy chọn đích \"Word Equation\" hoặc \"LaTeX\" nếu bạn muốn chuyển đổi."
            )
        if before["latex"] > 0:
            step1 = tmp_dir / "step_ltx_to_omml.docx"
            st_ltx = latex_bridge.convert_latex_docx_to_omml(cur_path, step1)
            errors += st_ltx["errors"]
            cur_path = step1
        st_mt = mt_engine.convert_docx(cur_path, out_path, font_pt=font_pt or 13)
        converted = st_mt["mt_added"]
        errors += st_mt["errors"]

    elif target == "omml":
        if before["mt"] == 0 and before["latex"] == 0:
            raise ValueError(
                f"File này đã là công thức Word Equation ({before['omml']} công thức). "
                "Hãy chọn đích \"MathType\" hoặc \"LaTeX\" nếu bạn muốn chuyển đổi."
            )
        if before["mt"] > 0:
            step1 = tmp_dir / "step_mt_to_omml.docx"
            st_mt = mt_to_omml.convert_mathtype_docx(cur_path, step1, font_pt=font_pt)
            converted += st_mt["omml_added"]
            errors += st_mt["errors"]
            cur_path = step1
        if before["latex"] > 0:
            st_ltx = latex_bridge.convert_latex_docx_to_omml(cur_path, out_path, font_pt=font_pt)
            converted += st_ltx["omml_added"]
            errors += st_ltx["errors"]
        else:
            shutil.copyfile(cur_path, out_path)

    elif target == "latex":
        if before["mt"] == 0 and before["omml"] == 0:
            raise ValueError(
                f"File này đã chứa công thức LaTeX ({before['latex']} công thức). "
                "Hãy chọn đích \"MathType\" hoặc \"Word Equation\" nếu bạn muốn chuyển đổi."
            )
        if before["mt"] > 0:
            step1 = tmp_dir / "step_mt_to_omml.docx"
            st_mt = mt_to_omml.convert_mathtype_docx(cur_path, step1)
            errors += st_mt["errors"]
            cur_path = step1
        st_ltx = latex_bridge.convert_omml_docx_to_latex(cur_path, out_path)
        converted = st_ltx["latex_added"]
        errors += st_ltx["errors"]

    else:
        raise ValueError("Định dạng đích không hợp lệ.")

    return {"before": before, "converted": converted, "errors": errors}


def _docx_response(out_path: Path, stem: str, target_norm: str, res: dict, pt: int | None, tmp_dir: Path, background_tasks: BackgroundTasks):
    suffix_map = {
        "mathtype": "_mathtype.docx",
        "omml": "_word_equation.docx",
        "latex": "_latex.docx",
    }
    download_name = stem + suffix_map[target_norm]
    encoded_name = quote(download_name)
    background_tasks.add_task(cleanup_dir, tmp_dir)

    return FileResponse(
        path=out_path,
        media_type=DOCX_MIME,
        headers={
            "Content-Disposition": f"attachment; filename=\"converted{suffix_map[target_norm]}\"; filename*=UTF-8''{encoded_name}",
            "X-Target": target_norm,
            "X-Converted": str(res["converted"]),
            "X-Failed": str(res["errors"]),
            "X-Font-Pt": str(pt) if pt else "auto",
            "X-Mt-Added": str(res["converted"] if target_norm == "mathtype" else 0),
            "X-Omml-Added": str(res["converted"] if target_norm == "omml" else 0),
            "X-Latex-Added": str(res["converted"] if target_norm == "latex" else 0),
        },
    )


@app.get("/health")
def health_check():
    return {
        "status": "ok",
        "engine": "mt_engine_v12",
        "formats": ["mathtype", "omml", "latex"],
        "input_modes": ["docx", "tex", "latex_paste"],
    }


@app.get("/api/check-tool")
def check_tool():
    return {"found": True, "engine": "mt_engine_v12 (MathType <-> Word Equation <-> LaTeX + Paste .tex)"}


@app.get("/", response_class=HTMLResponse)
def serve_home():
    return (BASE_DIR / "index.html").read_text(encoding="utf-8")


@app.post("/api/convert")
async def convert_file(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    target: str = Form("mathtype"),
    font_pt: str = Form("13"),
):
    orig_name = file.filename or "tailieu.docx"
    kind = _validate_upload_filename(orig_name)

    target_norm = _normalize_target(target)
    if target_norm not in ("mathtype", "omml", "latex"):
        raise HTTPException(status_code=400, detail="Định dạng đích phải là mathtype, omml hoặc latex.")

    pt = _parse_optional_font_pt(font_pt) if (kind == "docx" and target_norm == "omml") else _parse_font_pt(font_pt)
    tmp_dir = Path(tempfile.mkdtemp(prefix=f"conv_{target_norm}_"))
    in_path = tmp_dir / f"{uuid.uuid4().hex}_in.{kind}"
    out_path = tmp_dir / f"{uuid.uuid4().hex}_out.docx"

    try:
        await _save_upload(file, in_path)

        if kind == "pdf":
            try:
                res = await run_in_threadpool(
                    _run_pdf_conversion, in_path.read_bytes(), out_path, target_norm, pt, tmp_dir
                )
            except ValueError as ve:
                cleanup_dir(tmp_dir)
                return JSONResponse(status_code=422, content={"detail": str(ve)})
            return _docx_response(out_path, _safe_stem(Path(orig_name).stem), target_norm, res, pt, tmp_dir, background_tasks)

        if kind == "tex":
            latex_text = _read_tex_bytes(in_path.read_bytes())
            try:
                res = _run_latex_text_conversion(latex_text, out_path, target_norm, pt, tmp_dir)
            except ValueError as ve:
                cleanup_dir(tmp_dir)
                return JSONResponse(status_code=422, content={"detail": str(ve)})
            if not out_path.exists():
                cleanup_dir(tmp_dir)
                return JSONResponse(status_code=500, content={"detail": "Không tạo được file Word từ mã LaTeX."})
            return _docx_response(out_path, _safe_stem(Path(orig_name).stem), target_norm, res, pt, tmp_dir, background_tasks)

        if not is_valid_docx(in_path):
            raise HTTPException(status_code=400, detail="File .docx không hợp lệ hoặc bị hỏng.")

        try:
            res = _run_conversion(in_path, out_path, target_norm, pt, tmp_dir)
        except ValueError as ve:
            cleanup_dir(tmp_dir)
            return JSONResponse(status_code=422, content={"detail": str(ve)})

        if res["converted"] <= 0 or not out_path.exists():
            cleanup_dir(tmp_dir)
            return JSONResponse(
                status_code=500,
                content={"detail": f"Không chuyển đổi được công thức nào (lỗi: {res['errors']})."},
            )

        return _docx_response(out_path, _safe_stem(Path(orig_name).stem), target_norm, res, pt, tmp_dir, background_tasks)
    except HTTPException:
        cleanup_dir(tmp_dir)
        raise
    except Exception as exc:
        cleanup_dir(tmp_dir)
        return JSONResponse(status_code=500, content={"detail": f"Lỗi hệ thống: {exc}"})


@app.post("/api/convert-latex")
async def convert_pasted_latex(
    background_tasks: BackgroundTasks,
    latex_text: str = Form(...),
    target: str = Form("mathtype"),
    font_pt: str = Form("13"),
    filename: str = Form("de_toan"),
):
    if len(latex_text or "") > MAX_LATEX_CHARS:
        raise HTTPException(status_code=413, detail="Nội dung LaTeX vượt quá giới hạn 2 MB.")

    target_norm = _normalize_target(target)
    if target_norm not in ("mathtype", "omml"):
        raise HTTPException(status_code=400, detail="Định dạng đích cho mã LaTeX phải là MathType hoặc Word Equation.")

    pt = _parse_font_pt(font_pt)
    tmp_dir = Path(tempfile.mkdtemp(prefix=f"paste_{target_norm}_"))
    out_path = tmp_dir / f"{uuid.uuid4().hex}_out.docx"

    try:
        try:
            res = _run_latex_text_conversion(latex_text, out_path, target_norm, pt, tmp_dir)
        except ValueError as ve:
            cleanup_dir(tmp_dir)
            return JSONResponse(status_code=422, content={"detail": str(ve)})

        if not out_path.exists():
            cleanup_dir(tmp_dir)
            return JSONResponse(status_code=500, content={"detail": "Không tạo được file Word từ mã LaTeX."})

        return _docx_response(out_path, _safe_stem(filename, "de_toan"), target_norm, res, pt, tmp_dir, background_tasks)
    except HTTPException:
        cleanup_dir(tmp_dir)
        raise
    except Exception as exc:
        cleanup_dir(tmp_dir)
        return JSONResponse(status_code=500, content={"detail": f"Lỗi hệ thống: {exc}"})


@app.post("/api/convert-to-omml")
async def convert_to_omml_alias(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
):
    return await convert_file(background_tasks=background_tasks, file=file, target="omml", font_pt="12")