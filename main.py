import re
import shutil
import subprocess
import tempfile
import uuid
import zipfile
from pathlib import Path
from urllib.parse import quote

from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from lxml import etree

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
MAX_UPLOAD_BYTES = 15 * 1024 * 1024
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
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


def inspect_docx(path: Path) -> dict:
    """Đếm công thức Word (OMML), Equation 3.0 cũ, và đối tượng MathType OLE trong file .docx."""
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    omml_count = 0
    eq3_count = 0
    mt_ole_count = 0
    embed_files = 0
    progids = set()

    with zipfile.ZipFile(path, "r") as zf:
        for info in zf.infolist():
            name = info.filename
            if name.lower().startswith("word/embeddings/") and not name.endswith("/"):
                embed_files += 1
            if TARGET_XML_RE.match(name):
                try:
                    root = etree.fromstring(zf.read(name), parser=parser)
                except etree.XMLSyntaxError:
                    continue
                omml_count += sum(1 for _ in root.iter(f"{{{M_NS}}}oMath"))
                for ole in root.iter(f"{{{O_NS}}}OLEObject"):
                    pid = ole.get("ProgID", "")
                    if pid:
                        progids.add(pid)
                    if pid == "Equation.3":
                        eq3_count += 1
                    elif "DSMT" in pid or "MathType" in pid:
                        mt_ole_count += 1

    return {
        "omml": omml_count,
        "eq3": eq3_count,
        "mt_ole": mt_ole_count,
        "embeddings": embed_files,
        "progids": sorted(progids),
    }


def postprocess_docx(
    src_path: Path, dst_path: Path, unwrap_fallback: bool, force_dsmt4: bool
) -> tuple[int, int]:
    """Gỡ lớp mc:AlternateContent bọc OLE MathType và tùy chọn chuẩn hóa ProgID về Equation.DSMT4."""
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    unwrapped = 0
    progid_fixed = 0

    with zipfile.ZipFile(src_path, "r") as zin, zipfile.ZipFile(
        dst_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if TARGET_XML_RE.match(info.filename):
                try:
                    root = etree.fromstring(data, parser=parser)
                    changed = False

                    if unwrap_fallback:
                        alt_nodes = list(root.iter(f"{{{MC_NS}}}AlternateContent"))
                        for alt in reversed(alt_nodes):
                            parent = alt.getparent()
                            if parent is None:
                                continue
                            choice = alt.find(f"{{{MC_NS}}}Choice")
                            if choice is None:
                                continue
                            has_ole = (
                                choice.find(f".//{{{W_NS}}}object") is not None
                                or choice.find(f".//{{{O_NS}}}OLEObject") is not None
                            )
                            if not has_ole:
                                continue
                            children = list(choice)
                            if not children:
                                continue

                            target_parent = parent
                            insert_idx = list(parent).index(alt)

                            # Nếu công thức display nằm trong m:oMathPara, đưa OLE ra ngoài thẻ m:oMathPara
                            if parent.tag == f"{{{M_NS}}}oMathPara":
                                gp = parent.getparent()
                                if gp is not None:
                                    target_parent = gp
                                    insert_idx = list(gp).index(parent)
                                    gp.remove(parent)
                                else:
                                    continue
                            else:
                                parent.remove(alt)

                            offset = 0
                            for child in children:
                                # Nếu đặt trực tiếp w:object vào w:p thì bọc thêm w:r cho đúng chuẩn Word
                                if (
                                    target_parent.tag == f"{{{W_NS}}}p"
                                    and child.tag == f"{{{W_NS}}}object"
                                ):
                                    run = etree.Element(f"{{{W_NS}}}r")
                                    run.append(child)
                                    target_parent.insert(insert_idx + offset, run)
                                else:
                                    target_parent.insert(insert_idx + offset, child)
                                offset += 1

                            unwrapped += 1
                            changed = True

                    if force_dsmt4:
                        for ole in root.iter(f"{{{O_NS}}}OLEObject"):
                            pid = ole.get("ProgID", "")
                            if pid.startswith("Equation.DSMT") and pid != "Equation.DSMT4":
                                ole.set("ProgID", "Equation.DSMT4")
                                progid_fixed += 1
                                changed = True

                    if changed:
                        data = etree.tostring(
                            root, xml_declaration=True, encoding="UTF-8", standalone=True
                        )
                except etree.XMLSyntaxError:
                    pass

            zout.writestr(info, data)

    return unwrapped, progid_fixed


@app.get("/health")
def health_check():
    return {"status": "ok"}


@app.get("/api/check-tool")
def check_tool():
    exe = shutil.which("omml-converter")
    if not exe:
        return {
            "found": False,
            "message": "Không tìm thấy lệnh omml-converter trên máy chủ.",
        }
    try:
        proc = subprocess.run(
            [exe, "--help"], capture_output=True, text=True, timeout=15
        )
        output = (proc.stdout or "") + ("\n" + proc.stderr if proc.stderr else "")
        return {
            "found": True,
            "path": exe,
            "returncode": proc.returncode,
            "help": output.strip()[:2500],
        }
    except Exception as exc:
        return {"found": True, "path": exe, "error": str(exc)}


@app.get("/", response_class=HTMLResponse)
def serve_home():
    return (BASE_DIR / "index.html").read_text(encoding="utf-8")


@app.post("/api/convert")
async def convert_file(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    unwrap_fallback: str = Form("1"),
    force_dsmt4: str = Form("0"),
):
    orig_name = file.filename or "tailieu.docx"
    if not orig_name.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file Word đuôi .docx.")

    tmp_dir = Path(tempfile.mkdtemp(prefix="omml_mt_"))
    in_path = tmp_dir / f"{uuid.uuid4().hex}_in.docx"
    raw_out_path = tmp_dir / f"{uuid.uuid4().hex}_raw_out.docx"
    final_path = tmp_dir / f"{uuid.uuid4().hex}_final.docx"

    try:
        size = 0
        with in_path.open("wb") as f:
            while chunk := await file.read(1024 * 1024):
                size += len(chunk)
                if size > MAX_UPLOAD_BYTES:
                    raise HTTPException(
                        status_code=413, detail="File vượt quá giới hạn 15 MB."
                    )
                f.write(chunk)

        if not is_valid_docx(in_path):
            raise HTTPException(
                status_code=400, detail="File .docx không hợp lệ hoặc bị hỏng."
            )

        before = inspect_docx(in_path)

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
                        "Nếu công thức trong đề là ảnh chụp, chữ gõ thường hoặc LaTeX thì công cụ này sẽ không chuyển được."
                    ),
                    "before": before,
                },
            )

        proc = subprocess.run(
            ["omml-converter", str(in_path), "--output", str(raw_out_path)],
            capture_output=True,
            text=True,
            timeout=120,
        )

        cli_msg = ((proc.stderr or "") + " " + (proc.stdout or "")).strip()[:400]

        if proc.returncode != 0 or not raw_out_path.exists():
            cleanup_dir(tmp_dir)
            return JSONResponse(
                status_code=500,
                content={
                    "detail": f"Lệnh chuyển đổi báo lỗi: {cli_msg or 'Không rõ nguyên nhân.'}",
                    "before": before,
                },
            )

        after_raw = inspect_docx(raw_out_path)
        new_embeddings = after_raw["embeddings"] - before["embeddings"]
        new_mt_ole = after_raw["mt_ole"] - before["mt_ole"]

        if new_embeddings <= 0 and new_mt_ole <= 0:
            cleanup_dir(tmp_dir)
            return JSONResponse(
                status_code=422,
                content={
                    "detail": (
                        f"Tìm thấy {before['omml']} công thức Word nhưng bộ chuyển đổi KHÔNG tạo ra đối tượng MathType mới nào "
                        f"(tạo mới: {new_embeddings} file .bin, {new_mt_ole} thẻ OLE). "
                        f"Thông báo từ công cụ: {cli_msg or '(trống)'}"
                    ),
                    "before": before,
                    "after": after_raw,
                },
            )

        unwrapped, progid_fixed = postprocess_docx(
            raw_out_path,
            final_path,
            unwrap_fallback=(unwrap_fallback == "1"),
            force_dsmt4=(force_dsmt4 == "1"),
        )
        after_final = inspect_docx(final_path)

        download_name = Path(orig_name).stem + "_mathtype.docx"
        encoded_name = quote(download_name)
        background_tasks.add_task(cleanup_dir, tmp_dir)

        return FileResponse(
            path=final_path,
            media_type=DOCX_MIME,
            headers={
                "Content-Disposition": f"attachment; filename=\"converted_mathtype.docx\"; filename*=UTF-8''{encoded_name}",
                "X-Omml-Before": str(before["omml"]),
                "X-Omml-After": str(after_final["omml"]),
                "X-Mt-Added": str(max(new_embeddings, new_mt_ole)),
                "X-Unwrapped": str(unwrapped),
                "X-Progid-Fixed": str(progid_fixed),
                "X-Progids": quote(",".join(after_final["progids"])),
            },
        )
    except HTTPException:
        cleanup_dir(tmp_dir)
        raise
    except FileNotFoundError:
        cleanup_dir(tmp_dir)
        return JSONResponse(
            status_code=500,
            content={"detail": "Chưa tìm thấy công cụ omml-converter trên máy chủ."},
        )
    except subprocess.TimeoutExpired:
        cleanup_dir(tmp_dir)
        return JSONResponse(
            status_code=504,
            content={"detail": "File xử lý quá 2 phút. Hãy thử chia nhỏ đề rồi tải lại."},
        )
    except Exception as exc:
        cleanup_dir(tmp_dir)
        return JSONResponse(
            status_code=500,
            content={"detail": f"Lỗi hệ thống: {exc}"},
        )