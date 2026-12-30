import shutil
import subprocess
import tempfile
import uuid
import zipfile
from pathlib import Path
from urllib.parse import quote

from fastapi import BackgroundTasks, FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
MAX_UPLOAD_BYTES = 15 * 1024 * 1024
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def is_valid_docx(path: Path) -> bool:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            return "word/document.xml" in zf.namelist()
    except zipfile.BadZipFile:
        return False


def cleanup_dir(path: Path) -> None:
    shutil.rmtree(path, ignore_errors=True)


@app.get("/health")
def health_check():
    return {"status": "ok"}


@app.get("/", response_class=HTMLResponse)
def serve_home():
    return (BASE_DIR / "index.html").read_text(encoding="utf-8")


@app.post("/api/convert")
async def convert_file(background_tasks: BackgroundTasks, file: UploadFile = File(...)):
    orig_name = file.filename or "tailieu.docx"
    if not orig_name.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file Word đuôi .docx.")

    tmp_dir = Path(tempfile.mkdtemp(prefix="omml_mt_"))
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

        proc = subprocess.run(
            ["omml-converter", str(in_path), "--output", str(out_path)],
            capture_output=True,
            text=True,
            timeout=120,
        )

        if proc.returncode != 0 or not out_path.exists():
            detail = (proc.stderr or proc.stdout or "Không thể chuyển đổi file này.").strip()
            raise HTTPException(status_code=500, detail=f"Lỗi khi chuyển đổi: {detail[:400]}")

        download_name = Path(orig_name).stem + "_mathtype.docx"
        encoded_name = quote(download_name)
        background_tasks.add_task(cleanup_dir, tmp_dir)

        return FileResponse(
            path=out_path,
            media_type=DOCX_MIME,
            headers={
                "Content-Disposition": f"attachment; filename=\"converted_mathtype.docx\"; filename*=UTF-8''{encoded_name}"
            },
        )
    except HTTPException:
        cleanup_dir(tmp_dir)
        raise
    except FileNotFoundError:
        cleanup_dir(tmp_dir)
        raise HTTPException(
            status_code=500,
            detail="Chưa tìm thấy công cụ omml-converter trên máy chủ. Hãy gửi lại thông báo này để được chỉnh sửa.",
        )
    except subprocess.TimeoutExpired:
        cleanup_dir(tmp_dir)
        raise HTTPException(
            status_code=504,
            detail="File xử lý quá 2 phút. Thầy/cô thử chia nhỏ đề rồi tải lại nhé.",
        )
    except Exception as exc:
        cleanup_dir(tmp_dir)
        raise HTTPException(status_code=500, detail=f"Lỗi hệ thống: {exc}")