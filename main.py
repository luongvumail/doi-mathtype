import importlib.metadata
import io
import posixpath
import re
import shutil
import struct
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
V_NS = "urn:schemas-microsoft-com:vml"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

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


def _resolve_rel_target(target: str) -> str:
    t = target.replace("\\", "/")
    if t.startswith("/"):
        return posixpath.normpath(t.lstrip("/"))
    return posixpath.normpath(f"word/{t}")


def _inspect_media_header(name: str, data: bytes) -> dict:
    info = {"file": name, "size_bytes": len(data), "head_hex": data[:32].hex(" ")}
    low = name.lower()
    if low.endswith(".wmf") and len(data) >= 22:
        magic = struct.unpack_from("<I", data, 0)[0]
        if magic == 0x9AC6CDD7:
            left, top, right, bottom = struct.unpack_from("<4h", data, 6)
            inch = struct.unpack_from("<H", data, 14)[0]
            info["type"] = "placeable_wmf"
            info["bbox"] = [left, top, right, bottom]
            info["inch"] = inch
            if inch:
                info["width_pt"] = round((right - left) / inch * 72, 2)
                info["height_pt"] = round((bottom - top) / inch * 72, 2)
        else:
            info["type"] = "raw_wmf_no_placeable_header"
    elif low.endswith(".emf") and len(data) >= 48:
        rec_type = struct.unpack_from("<I", data, 0)[0]
        sig = data[40:44]
        if rec_type == 1 and sig == b" EMF":
            bounds = struct.unpack_from("<4i", data, 8)
            frame = struct.unpack_from("<4i", data, 24)
            info["type"] = "emf"
            info["bounds_px"] = list(bounds)
            info["frame_001mm"] = list(frame)
            info["width_pt"] = round((frame[2] - frame[0]) / 2540 * 72, 2)
            info["height_pt"] = round((frame[3] - frame[1]) / 2540 * 72, 2)
        else:
            info["type"] = "emf_unknown"
    elif low.endswith(".png") and len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack_from(">II", data, 16)
        info["type"] = "png"
        info["width_px"] = w
        info["height_px"] = h
    return info


def _extract_ole2_equation_native(data: bytes) -> dict:
    info = {
        "size_bytes": len(data),
        "is_ole2": data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1",
        "dir_names": [],
        "eq_native_len": 0,
        "eq_native_hex": "",
    }
    if not info["is_ole2"] or len(data) < 512:
        return info
    try:
        u_sec_shift, u_mini_shift = struct.unpack_from("<HH", data, 30)
        sec_size = 1 << u_sec_shift
        mini_size = 1 << u_mini_shift
        first_dir = struct.unpack_from("<I", data, 48)[0]
        mini_cutoff = struct.unpack_from("<I", data, 56)[0]
        first_minifat = struct.unpack_from("<I", data, 60)[0]
        difat_ids = [
            s for s in struct.unpack_from("<109I", data, 76) if s < 0xFFFFFFFC
        ]

        def read_sec(sid: int) -> bytes:
            off = (sid + 1) * sec_size
            return data[off : off + sec_size]

        fat = []
        for s in difat_ids:
            sec = read_sec(s)
            if len(sec) >= 4:
                fat.extend(struct.unpack_from(f"<{len(sec) // 4}I", sec, 0))

        def read_chain(start: int, table: list, unit_read, limit: int = 0) -> bytes:
            out = bytearray()
            sid = start
            seen = set()
            max_len = limit if limit > 0 else 2_000_000
            while sid < 0xFFFFFFFC and sid not in seen and len(out) < max_len:
                seen.add(sid)
                out.extend(unit_read(sid))
                if sid >= len(table):
                    break
                sid = table[sid]
            return bytes(out[:limit]) if limit > 0 else bytes(out)

        dir_raw = read_chain(first_dir, fat, read_sec)
        root_entry = None
        entries = []
        for i in range(0, len(dir_raw) - 127, 128):
            rec = dir_raw[i : i + 128]
            name_len = struct.unpack_from("<H", rec, 64)[0]
            etype = rec[66]
            if etype == 0 or name_len < 2 or name_len > 64:
                continue
            name = rec[: name_len - 2].decode("utf-16le", "replace")
            start_s = struct.unpack_from("<I", rec, 116)[0]
            s_size = (
                struct.unpack_from("<Q", rec, 120)[0]
                if sec_size == 4096
                else struct.unpack_from("<I", rec, 120)[0]
            )
            entries.append((name, etype, start_s, s_size))
            info["dir_names"].append(f"{name}({s_size})")
            if etype == 5:
                root_entry = (start_s, s_size)

        minifat = []
        ministream = b""
        if first_minifat < 0xFFFFFFFC and root_entry and root_entry[1] > 0:
            mf_raw = read_chain(first_minifat, fat, read_sec)
            if len(mf_raw) >= 4:
                minifat = list(struct.unpack_from(f"<{len(mf_raw) // 4}I", mf_raw, 0))
            ministream = read_chain(root_entry[0], fat, read_sec, root_entry[1])

        for name, etype, start_s, s_size in entries:
            if etype == 2 and name.lower() == "equation native":
                if s_size == 0:
                    stream = b""
                elif s_size < mini_cutoff and minifat and ministream:
                    def read_mini(msid: int) -> bytes:
                        off = msid * mini_size
                        return ministream[off : off + mini_size]

                    stream = read_chain(start_s, minifat, read_mini, s_size)
                else:
                    stream = read_chain(start_s, fat, read_sec, s_size)
                info["eq_native_len"] = len(stream)
                info["eq_native_hex"] = stream[:700].hex(" ")
                break
    except Exception as exc:
        info["ole_error"] = str(exc)

    if not info["eq_native_hex"]:
        idx = data.find(b"\x1c\x00\x00\x00\x02\x00")
        if idx == -1:
            idx = data.find(b"\x1c\x00")
        if idx != -1:
            info["fallback_hex"] = data[idx : idx + 256].hex(" ")
    return info


def _inspect_omml_engine() -> dict:
    info = {"cli_path": shutil.which("omml-converter"), "dists": [], "py_files": [], "snippets": {}}
    cli = info["cli_path"]
    if cli and Path(cli).is_file():
        try:
            if Path(cli).stat().st_size < 10000:
                info["cli_script"] = Path(cli).read_text("utf-8", "replace")[:1500]
        except Exception as exc:
            info["cli_script_error"] = str(exc)

    keywords = ("cli", "main", "mtef", "ole", "wmf", "emf", "preview", "render", "font", "style", "convert")
    budget = 26000
    for dist in importlib.metadata.distributions():
        dname = dist.metadata.get("Name") or ""
        if "omml" not in dname.lower():
            continue
        info["dists"].append({"name": dname, "version": dist.version})
        files = list(dist.files or [])
        py_entries = []
        for f in files:
            p = str(f)
            if p.endswith(".py") and "__pycache__" not in p:
                py_entries.append((p, Path(dist.locate_file(f))))
        info["py_files"] = [p for p, _ in py_entries[:30]]
        for rel, full_p in py_entries:
            if budget <= 0:
                break
            low = rel.lower()
            if not any(k in low for k in keywords):
                continue
            try:
                if full_p.is_file() and full_p.stat().st_size < 80000:
                    txt = full_p.read_text("utf-8", "replace")
                    chunk = txt[: min(3500, budget)]
                    info["snippets"][rel] = chunk
                    budget -= len(chunk)
            except Exception:
                pass
    return info


@app.get("/health")
def health_check():
    return {"status": "ok"}


@app.get("/api/check-tool")
def check_tool():
    exe = shutil.which("omml-converter")
    if not exe:
        return {"found": False, "message": "Không tìm thấy lệnh omml-converter trên máy chủ."}
    try:
        proc = subprocess.run([exe, "--help"], capture_output=True, text=True, timeout=15)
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
                    raise HTTPException(status_code=413, detail="File vượt quá giới hạn 15 MB.")
                f.write(chunk)

        if not is_valid_docx(in_path):
            raise HTTPException(status_code=400, detail="File .docx không hợp lệ hoặc bị hỏng.")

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
                        "Nếu công thức là ảnh chụp, chữ gõ thường hoặc LaTeX thì công cụ này sẽ không chuyển được."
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


@app.get("/compare", response_class=HTMLResponse)
def compare_page():
    return r"""<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <title>So sánh công thức web và MathType chuẩn</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; max-width: 780px; margin: 30px auto; padding: 16px; background: #f8fafc; color: #0f172a; }
    .card { background: #fff; padding: 24px; border-radius: 14px; box-shadow: 0 8px 24px rgba(15,23,42,.08); }
    button { padding: 10px 14px; border: 0; border-radius: 8px; background: #2563eb; color: #fff; font-weight: 600; cursor: pointer; margin: 10px 8px 0 0; }
    button.sec { background: #334155; }
    pre { background: #0f172a; color: #e2e8f0; padding: 14px; border-radius: 10px; overflow: auto; max-height: 460px; white-space: pre-wrap; font-size: .78rem; margin-top: 14px; display: none; }
  </style>
</head>
<body>
  <div class="card">
    <h2>So sánh 2 công thức 1/2 &amp; kiểm tra bộ chuyển đổi</h2>
    <p>Chọn file Word đang chứa <b>cả 2 công thức 1/2</b> (bên trái do web tạo, bên phải do MathType tự gõ). Tốt nhất nên gửi thêm hoặc chọn file <b>chưa bấm Ctrl+S</b> nếu còn giữ.</p>
    <input type="file" id="f" accept=".docx" /><br />
    <button id="go">Phân tích &amp; So sánh</button>
    <button id="cp" class="sec" style="display:none;">Copy kết quả</button>
    <button id="dl" class="sec" style="display:none;">Tải file kết quả (.txt)</button>
    <pre id="out"></pre>
  </div>
  <script>
    let lastText = '';
    const out = document.getElementById('out');
    const cp = document.getElementById('cp');
    const dl = document.getElementById('dl');
    document.getElementById('go').onclick = async () => {
      const f = document.getElementById('f').files[0];
      if (!f) return alert('Chưa chọn file .docx');
      out.style.display = 'block';
      out.textContent = 'Đang phân tích file và bộ chuyển đổi...';
      cp.style.display = 'none';
      dl.style.display = 'none';
      try {
        const fd = new FormData();
        fd.append('file', f);
        const res = await fetch('/api/compare', { method: 'POST', body: fd });
        const text = await res.text();
        try {
          lastText = JSON.stringify(JSON.parse(text), null, 2);
        } catch {
          lastText = text;
        }
        out.textContent = lastText;
        cp.style.display = 'inline-block';
        dl.style.display = 'inline-block';
      } catch (e) {
        out.textContent = 'Lỗi: ' + e.message;
      }
    };
    cp.onclick = async () => {
      try {
        await navigator.clipboard.writeText(lastText);
        cp.textContent = 'Đã copy!';
        setTimeout(() => (cp.textContent = 'Copy kết quả'), 2000);
      } catch {
        alert('Không tự copy được — hãy bấm nút Tải file kết quả (.txt) nhé.');
      }
    };
    dl.onclick = () => {
      const blob = new Blob([lastText], { type: 'text/plain;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'ket_qua_so_sanh.txt';
      a.click();
    };
  </script>
</body>
</html>"""


@app.post("/api/compare")
async def compare_docx_and_engine(file: UploadFile = File(...)):
    raw = await file.read()
    if len(raw) > MAX_UPLOAD_BYTES:
        raise HTTPException(status_code=413, detail="File lớn hơn 15 MB.")
    result = {
        "filename": file.filename,
        "content_types": "",
        "objects": [],
        "engine": _inspect_omml_engine(),
    }
    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
            names = set(zf.namelist())
            result["zip_count"] = len(names)
            if "[Content_Types].xml" in names:
                result["content_types"] = zf.read("[Content_Types].xml").decode("utf-8", "replace")[:2000]
            rels_map = {}
            if "word/_rels/document.xml.rels" in names:
                rel_bytes = zf.read("word/_rels/document.xml.rels")
                rel_root = etree.fromstring(
                    rel_bytes,
                    etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False),
                )
                for rel in rel_root:
                    if rel.tag.endswith("Relationship"):
                        rid = rel.get("Id")
                        tgt = rel.get("Target")
                        if rid and tgt:
                            rels_map[rid] = _resolve_rel_target(tgt)
            if "word/document.xml" in names:
                root = etree.fromstring(
                    zf.read("word/document.xml"),
                    etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False),
                )
                result["omml_count"] = sum(1 for _ in root.iter(f"{{{M_NS}}}oMath"))
                runs = [r for r in root.iter(f"{{{W_NS}}}r") if r.find(f".//{{{W_NS}}}object") is not None]
                result["object_count"] = len(runs)
                for idx, r in enumerate(runs[:6], start=1):
                    entry = {
                        "index": idx,
                        "run_xml": etree.tostring(r, encoding="unicode")[:1500],
                    }
                    im = r.find(f".//{{{V_NS}}}imagedata")
                    if im is not None:
                        irid = im.get(f"{{{R_NS}}}id")
                        ip = rels_map.get(irid, "")
                        if ip in names:
                            entry["media"] = _inspect_media_header(ip, zf.read(ip))
                        else:
                            entry["media_missing"] = f"{irid} -> {ip}"
                    ole = r.find(f".//{{{O_NS}}}OLEObject")
                    if ole is not None:
                        orid = ole.get(f"{{{R_NS}}}id")
                        op = rels_map.get(orid, "")
                        if op in names:
                            entry["ole"] = _extract_ole2_equation_native(zf.read(op))
                        else:
                            entry["ole_missing"] = f"{orid} -> {op}"
                    result["objects"].append(entry)
    except Exception as exc:
        result["error"] = str(exc)
    return result