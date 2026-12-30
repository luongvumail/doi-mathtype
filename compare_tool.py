import base64
from collections import Counter
import importlib.metadata
import io
import posixpath
import re
import struct
import zipfile

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse
from lxml import etree

MAX_UPLOAD_BYTES = 15 * 1024 * 1024
MAX_OBJECTS_PER_FILE = 300
MAX_MTEF_HEX_BYTES = 3000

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
_STYLE_DIM_RE = re.compile(
    r"\b(width|height)\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*(pt|in|cm|mm|px)\b",
    re.IGNORECASE,
)
_UNIT_TO_PT = {
    "pt": 1.0,
    "in": 72.0,
    "cm": 72.0 / 2.54,
    "mm": 72.0 / 25.4,
    "px": 72.0 / 96.0,
}


def _xml_parser():
    return etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)


def _resolve_rel_target(xml_name: str, target: str) -> str:
    t = target.replace("\\", "/")
    if t.startswith("/"):
        return posixpath.normpath(t.lstrip("/"))
    base_dir = posixpath.dirname(xml_name)
    return posixpath.normpath(posixpath.join(base_dir, t))


def _rels_path_for(xml_name: str) -> str:
    return posixpath.join(
        posixpath.dirname(xml_name), "_rels", posixpath.basename(xml_name) + ".rels"
    )


def _parse_style_pt(style: str) -> dict:
    out = {}
    for m in _STYLE_DIM_RE.finditer(style or ""):
        prop = m.group(1).lower()
        val = float(m.group(2)) * _UNIT_TO_PT[m.group(3).lower()]
        out[f"style_{prop}_pt"] = round(val, 2)
    return out


def _decode_clsid(clsid: bytes) -> str:
    if len(clsid) != 16:
        return ""
    d1, d2, d3 = struct.unpack_from("<IHH", clsid, 0)
    d4 = clsid[8:10].hex().upper()
    d5 = clsid[10:16].hex().upper()
    return f"{{{d1:08X}-{d2:04X}-{d3:04X}-{d4}-{d5}}}"


def _inspect_png_dpi(data: bytes) -> dict:
    info = {}
    pos = 8
    while pos + 12 <= len(data):
        length = struct.unpack_from(">I", data, pos)[0]
        ctype = data[pos + 4 : pos + 8]
        cdata = data[pos + 8 : pos + 8 + length]
        if ctype == b"IHDR" and len(cdata) >= 8:
            w, h = struct.unpack_from(">II", cdata, 0)
            info["width_px"] = w
            info["height_px"] = h
        elif ctype == b"pHYs" and len(cdata) >= 9:
            ppux, ppuy, unit = struct.unpack_from(">IIB", cdata, 0)
            if unit == 1 and ppux > 0 and ppuy > 0:
                info["dpi_x"] = round(ppux * 0.0254, 1)
                info["dpi_y"] = round(ppuy * 0.0254, 1)
        elif ctype == b"IEND":
            break
        pos += 12 + length
    if "width_px" in info and "dpi_x" in info and info["dpi_x"] > 0:
        info["media_w_pt"] = round(info["width_px"] * 72.0 / info["dpi_x"], 2)
    if "height_px" in info and "dpi_y" in info and info["dpi_y"] > 0:
        info["media_h_pt"] = round(info["height_px"] * 72.0 / info["dpi_y"], 2)
    return info


def _inspect_media(name: str, data: bytes) -> dict:
    ext = posixpath.splitext(name)[1].lower()
    info = {"file": name, "ext": ext, "size_bytes": len(data)}
    if ext == ".wmf" and len(data) >= 22:
        magic = struct.unpack_from("<I", data, 0)[0]
        if magic == 0x9AC6CDD7:
            left, top, right, bottom = struct.unpack_from("<4h", data, 6)
            inch = struct.unpack_from("<H", data, 14)[0]
            info["type"] = "placeable_wmf"
            info["bbox"] = [left, top, right, bottom]
            info["inch"] = inch
            if inch > 0:
                info["media_w_pt"] = round((right - left) / inch * 72.0, 2)
                info["media_h_pt"] = round((bottom - top) / inch * 72.0, 2)
        else:
            info["type"] = "raw_wmf"
        info["head_hex"] = data[:48].hex(" ")
    elif ext == ".emf" and len(data) >= 48:
        rec_type = struct.unpack_from("<I", data, 0)[0]
        sig = data[40:44]
        if rec_type == 1 and sig == b" EMF":
            bounds = struct.unpack_from("<4i", data, 8)
            frame = struct.unpack_from("<4i", data, 24)
            info["type"] = "emf"
            info["bounds_px"] = list(bounds)
            info["frame_001mm"] = list(frame)
            info["media_w_pt"] = round((frame[2] - frame[0]) / 2540.0 * 72.0, 2)
            info["media_h_pt"] = round((frame[3] - frame[1]) / 2540.0 * 72.0, 2)
        else:
            info["type"] = "emf_unknown"
        info["head_hex"] = data[:48].hex(" ")
    elif ext == ".png" and len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        info["type"] = "png"
        info.update(_inspect_png_dpi(data))
    else:
        info["type"] = ext.lstrip(".") or "unknown"
        info["head_hex"] = data[:32].hex(" ")
    return info


def _parse_ole2_all_streams(data: bytes) -> dict:
    out = {
        "size_bytes": len(data),
        "is_ole2": len(data) >= 512 and data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1",
        "dir_names": [],
        "streams": {},
    }
    if not out["is_ole2"]:
        return out
    try:
        u_sec_shift, u_mini_shift = struct.unpack_from("<HH", data, 30)
        if u_sec_shift not in (9, 12) or u_mini_shift not in (6, 7):
            out["ole_error"] = f"Unexpected sector shifts: {u_sec_shift}/{u_mini_shift}"
            return out
        sec_size = 1 << u_sec_shift
        mini_size = 1 << u_mini_shift
        first_dir = struct.unpack_from("<I", data, 48)[0]
        mini_cutoff = struct.unpack_from("<I", data, 56)[0]
        first_minifat = struct.unpack_from("<I", data, 60)[0]
        difat_ids = [s for s in struct.unpack_from("<109I", data, 76) if s < 0xFFFFFFFC]
        out["sector_size"] = sec_size
        out["mini_cutoff"] = mini_cutoff

        def read_sec(sid: int) -> bytes:
            off = (sid + 1) * sec_size
            if off < 0 or off + sec_size > len(data):
                return b""
            return data[off : off + sec_size]

        fat = []
        for s in difat_ids:
            sec = read_sec(s)
            if len(sec) >= 4:
                fat.extend(struct.unpack_from(f"<{len(sec) // 4}I", sec, 0))

        def read_chain(start: int, table: list, unit_read, limit: int = 0) -> bytes:
            buf = bytearray()
            sid = start
            seen = set()
            max_len = limit if limit > 0 else 2_000_000
            while sid < 0xFFFFFFFC and sid not in seen and len(buf) < max_len:
                seen.add(sid)
                chunk = unit_read(sid)
                if not chunk:
                    break
                buf.extend(chunk)
                if sid >= len(table):
                    break
                sid = table[sid]
            return bytes(buf[:limit]) if limit > 0 else bytes(buf)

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
            clsid = rec[80:96]
            start_s = struct.unpack_from("<I", rec, 116)[0]
            s_size = (
                struct.unpack_from("<Q", rec, 120)[0]
                if sec_size == 4096
                else struct.unpack_from("<I", rec, 120)[0]
            )
            entries.append((name, etype, start_s, s_size))
            out["dir_names"].append(f"{name}({s_size})")
            if etype == 5:
                root_entry = (start_s, s_size)
                out["root_clsid_hex"] = clsid.hex(" ")
                out["root_clsid_guid"] = _decode_clsid(clsid)

        minifat = []
        ministream = b""
        if first_minifat < 0xFFFFFFFC and root_entry and root_entry[1] > 0:
            mf_raw = read_chain(first_minifat, fat, read_sec)
            if len(mf_raw) >= 4:
                minifat = list(struct.unpack_from(f"<{len(mf_raw) // 4}I", mf_raw, 0))
            ministream = read_chain(root_entry[0], fat, read_sec, root_entry[1])

        for name, etype, start_s, s_size in entries:
            if etype != 2:
                continue
            if s_size == 0:
                stream = b""
            elif s_size < mini_cutoff and minifat and ministream:
                stream = read_chain(
                    start_s,
                    minifat,
                    lambda msid: ministream[msid * mini_size : (msid + 1) * mini_size],
                    s_size,
                )
            else:
                stream = read_chain(start_s, fat, read_sec, s_size)
            out["streams"][name] = stream
    except Exception as exc:
        out["ole_error"] = str(exc)
    return out


def _peek_mtef(stream: bytes) -> dict:
    if not stream:
        return {}
    info = {"eq_native_len": len(stream)}
    mtef = stream
    if len(stream) >= 28:
        cb_hdr = struct.unpack_from("<I", stream, 0)[0]
        if cb_hdr == 28:
            ver, cf, cb_obj = struct.unpack_from("<HHI", stream, 4)
            info["cb_hdr"] = cb_hdr
            info["hdr_version"] = ver
            info["hdr_cf"] = cf
            info["cb_object"] = cb_obj
            info["eq_hdr_hex"] = stream[:28].hex(" ")
            if 0 < cb_obj <= len(stream) - 28:
                mtef = stream[28 : 28 + cb_obj]
            else:
                mtef = stream[28:]
    info["mtef_len"] = len(mtef)
    if len(mtef) >= 6:
        info["mtef_ver"] = mtef[0]
        info["platform"] = mtef[1]
        info["product"] = mtef[2]
        info["prod_ver"] = mtef[3]
        info["prod_subver"] = mtef[4]
        z = mtef.find(b"\x00", 5)
        pos = 5
        if z != -1 and z < 40:
            info["app_key"] = mtef[5:z].decode("ascii", "replace")
            pos = z + 1
            if pos < len(mtef):
                info["eqn_opts"] = mtef[pos]
                pos += 1
        fonts = []
        encodings = []
        while pos < len(mtef):
            rec = mtef[pos]
            if rec == 0x13:  # ENCODING_DEF
                nz = mtef.find(b"\x00", pos + 1)
                if nz == -1 or nz - pos > 64:
                    break
                encodings.append(mtef[pos + 1 : nz].decode("ascii", "replace"))
                pos = nz + 1
            elif rec == 0x11 and pos + 2 < len(mtef):  # FONT_DEF
                enc_idx = mtef[pos + 1]
                nz = mtef.find(b"\x00", pos + 2)
                if nz == -1 or nz - pos > 80:
                    break
                fname = mtef[pos + 2 : nz].decode("ascii", "replace")
                fonts.append(f"{fname}(enc={enc_idx})")
                pos = nz + 1
            elif rec == 0x12:  # EQN_PREFS
                info["prefs_offset"] = pos
                break
            else:
                break
        if encodings:
            info["encodings"] = encodings
        if fonts:
            info["fonts"] = fonts
    info["mtef_truncated"] = len(mtef) > MAX_MTEF_HEX_BYTES
    info["mtef_hex"] = mtef[:MAX_MTEF_HEX_BYTES].hex(" ")
    return info


def _extract_context(elem) -> str:
    p = elem.getparent()
    while p is not None and etree.QName(p).localname != "p":
        p = p.getparent()
    if p is None:
        return ""
    target_ancestors = set()
    cur = elem
    while cur is not None and cur is not p:
        target_ancestors.add(cur)
        cur = cur.getparent()

    before_parts = []
    after_parts = []
    seen = False

    def walk(node):
        nonlocal seen
        if node is elem:
            seen = True
            return
        local = etree.QName(node).localname
        ns = etree.QName(node).namespace
        if local in ("object", "oMath", "oMathPara", "Fallback") and node not in target_ancestors:
            return
        if local == "t" and ns == W_NS and node.text:
            if seen:
                after_parts.append(node.text)
            else:
                before_parts.append(node.text)
            return
        for ch in node:
            walk(ch)

    walk(p)
    b_txt = re.sub(r"\s+", " ", "".join(before_parts)).strip()[-35:]
    a_txt = re.sub(r"\s+", " ", "".join(after_parts)).strip()[:20]
    if b_txt and a_txt:
        return f"{b_txt} [CT] {a_txt}"
    if b_txt:
        return f"{b_txt} [CT]"
    if a_txt:
        return f"[CT] {a_txt}"
    return "[CT]"


def _in_tag(elem, ns: str, local: str) -> bool:
    cur = elem.getparent()
    target = f"{{{ns}}}{local}"
    while cur is not None:
        if cur.tag == target:
            return True
        cur = cur.getparent()
    return False


def _extract_run_pos(elem):
    r = elem.getparent()
    while r is not None and r.tag != f"{{{W_NS}}}r":
        if etree.QName(r).localname == "p":
            return None
        r = r.getparent()
    if r is None:
        return None
    rpr = r.find(f"{{{W_NS}}}rPr")
    if rpr is None:
        return None
    pos_el = rpr.find(f"{{{W_NS}}}position")
    if pos_el is None:
        return None
    val = pos_el.get(f"{{{W_NS}}}val")
    try:
        return int(val)
    except (TypeError, ValueError):
        return val


def _analyze_docx(raw_bytes: bytes, filename: str, capture_ref_templates: bool = False) -> dict:
    parser = _xml_parser()
    report = {
        "filename": filename,
        "size_bytes": len(raw_bytes),
        "zip_count": 0,
        "omml_count": 0,
        "object_count": 0,
        "embeddings_count": 0,
        "media_count": 0,
        "alt_content_ole_count": 0,
        "progids": [],
        "objects": [],
        "truncated_objects": False,
        "omml_items": [],
        "truncated_omml": False,
        "content_types": "",
        "rels_sample": [],
    }
    if capture_ref_templates:
        report["reference_ole_streams"] = {}
        report["sample_media_b64"] = []

    progids = set()
    ref_captured = False

    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        names = zf.namelist()
        name_set = set(names)
        report["zip_count"] = len(names)
        for n in names:
            low = n.lower()
            if low.startswith("word/embeddings/") and not n.endswith("/"):
                report["embeddings_count"] += 1
            elif low.startswith("word/media/") and not n.endswith("/"):
                report["media_count"] += 1

        if "[Content_Types].xml" in name_set:
            report["content_types"] = zf.read("[Content_Types].xml").decode("utf-8", "replace")[:4000]

        for xml_name in sorted(n for n in names if TARGET_XML_RE.match(n)):
            try:
                root = etree.fromstring(zf.read(xml_name), parser=parser)
            except etree.XMLSyntaxError:
                continue

            rels_name = _rels_path_for(xml_name)
            rel_map = {}
            if rels_name in name_set:
                try:
                    rel_root = etree.fromstring(zf.read(rels_name), parser=parser)
                    for rel in rel_root:
                        if not rel.tag.endswith("Relationship"):
                            continue
                        rid = rel.get("Id")
                        tgt = rel.get("Target")
                        rtype = rel.get("Type", "")
                        if rid and tgt:
                            rel_map[rid] = _resolve_rel_target(xml_name, tgt)
                            if (
                                len(report["rels_sample"]) < 8
                                and ("oleObject" in rtype or "image" in rtype)
                            ):
                                report["rels_sample"].append(
                                    {"xml": rels_name, "Id": rid, "Type": rtype, "Target": tgt}
                                )
                except etree.XMLSyntaxError:
                    pass

            p_index_map = {p: i + 1 for i, p in enumerate(root.iter(f"{{{W_NS}}}p"))}

            def get_p_idx(node):
                cur = node
                while cur is not None:
                    if cur in p_index_map:
                        return p_index_map[cur]
                    cur = cur.getparent()
                return None

            # 1) OMML equations (excluding mc:Fallback duplicates)
            for om in root.iter(f"{{{M_NS}}}oMath"):
                if _in_tag(om, MC_NS, "Fallback"):
                    continue
                report["omml_count"] += 1
                if len(report["omml_items"]) < MAX_OBJECTS_PER_FILE:
                    parent = om.getparent()
                    is_disp = parent is not None and parent.tag == f"{{{M_NS}}}oMathPara"
                    xml_str = etree.tostring(parent if is_disp else om, encoding="unicode")
                    report["omml_items"].append(
                        {
                            "index": report["omml_count"],
                            "xml_part": xml_name,
                            "paragraph_index": get_p_idx(om),
                            "context": _extract_context(om),
                            "is_display": is_disp,
                            "xml_truncated": len(xml_str) > 4000,
                            "xml": xml_str[:4000],
                        }
                    )
                else:
                    report["truncated_omml"] = True

            # 2) OLE objects (<w:object>)
            for obj in root.iter(f"{{{W_NS}}}object"):
                report["object_count"] += 1
                in_alt = _in_tag(obj, MC_NS, "AlternateContent")
                if in_alt:
                    report["alt_content_ole_count"] += 1
                ole_el = obj.find(f".//{{{O_NS}}}OLEObject")
                pid = ole_el.get("ProgID", "") if ole_el is not None else ""
                if pid:
                    progids.add(pid)

                if len(report["objects"]) >= MAX_OBJECTS_PER_FILE:
                    report["truncated_objects"] = True
                    continue

                shape_el = obj.find(f".//{{{V_NS}}}shape")
                img_el = obj.find(f".//{{{V_NS}}}imagedata")
                style_str = shape_el.get("style", "") if shape_el is not None else ""
                entry = {
                    "index": report["object_count"],
                    "xml_part": xml_name,
                    "paragraph_index": get_p_idx(obj),
                    "context": _extract_context(obj),
                    "in_alternate_content": in_alt,
                    "run_position_hp": _extract_run_pos(obj),
                    "dxaOrig": obj.get(f"{{{W_NS}}}dxaOrig"),
                    "dyaOrig": obj.get(f"{{{W_NS}}}dyaOrig"),
                    "shape_id": shape_el.get("id") if shape_el is not None else None,
                    "shape_style": style_str,
                    "ole_attrs": dict(ole_el.attrib) if ole_el is not None else {},
                    "progid": pid,
                }
                entry.update(_parse_style_pt(style_str))

                if img_el is not None:
                    irid = img_el.get(f"{{{R_NS}}}id")
                    ip = rel_map.get(irid, "") if irid else ""
                    if ip in name_set:
                        mbytes = zf.read(ip)
                        entry["media"] = _inspect_media(ip, mbytes)
                        if (
                            capture_ref_templates
                            and entry["index"] in {6, 22, 45, 47, 52, 55}
                            and entry["media"]["ext"] in (".wmf", ".emf")
                            and len(mbytes) <= 6000
                        ):
                            report["sample_media_b64"].append(
                                {
                                    "index": entry["index"],
                                    "file": ip,
                                    "size_bytes": len(mbytes),
                                    "b64": base64.b64encode(mbytes).decode("ascii"),
                                }
                            )
                    else:
                        entry["media_missing"] = f"{irid} -> {ip}"
                else:
                    entry["media"] = None

                if ole_el is not None:
                    orid = ole_el.get(f"{{{R_NS}}}id")
                    op = rel_map.get(orid, "") if orid else ""
                    if op in name_set:
                        obytes = zf.read(op)
                        ole_info = _parse_ole2_all_streams(obytes)
                        eq_stream = b""
                        for sname, sdata in ole_info["streams"].items():
                            if sname.lower() == "equation native":
                                eq_stream = sdata
                                break
                        entry["ole"] = {
                            "file": op,
                            "size_bytes": ole_info["size_bytes"],
                            "is_ole2": ole_info["is_ole2"],
                            "sector_size": ole_info.get("sector_size"),
                            "mini_cutoff": ole_info.get("mini_cutoff"),
                            "dir_names": ole_info["dir_names"],
                            "root_clsid_guid": ole_info.get("root_clsid_guid"),
                            "mtef": _peek_mtef(eq_stream),
                        }
                        if ole_info.get("ole_error"):
                            entry["ole"]["ole_error"] = ole_info["ole_error"]
                        if capture_ref_templates and not ref_captured and ole_info["is_ole2"]:
                            ref_captured = True
                            ref = {
                                "from_index": entry["index"],
                                "root_clsid_hex": ole_info.get("root_clsid_hex", ""),
                                "root_clsid_guid": ole_info.get("root_clsid_guid", ""),
                                "aux_streams_hex": {},
                            }
                            for sname, sdata in ole_info["streams"].items():
                                if sname.lower() != "equation native" and len(sdata) <= 1024:
                                    ref["aux_streams_hex"][sname] = sdata.hex(" ")
                            report["reference_ole_streams"] = ref
                    else:
                        entry["ole_missing"] = f"{orid} -> {op}"

                report["objects"].append(entry)

    report["progids"] = sorted(progids)
    return report


def _build_pair_diffs(web_rep: dict, std_rep: dict) -> list:
    w_objs = web_rep["objects"]
    s_objs = std_rep["objects"]
    n = max(len(w_objs), len(s_objs))
    pairs = []
    for i in range(n):
        w = w_objs[i] if i < len(w_objs) else None
        s = s_objs[i] if i < len(s_objs) else None
        issues = []
        if w is None:
            issues.append("missing_in_web")
        elif s is None:
            issues.append("missing_in_std")
        else:
            if w.get("media") is None:
                issues.append("web_missing_media")
            if w.get("in_alternate_content"):
                issues.append("web_wrapped_mc_alt")
            if w.get("progid") != s.get("progid"):
                issues.append("progid_diff")
            w_h = w.get("style_height_pt") or (w.get("media") or {}).get("media_h_pt")
            s_h = s.get("style_height_pt") or (s.get("media") or {}).get("media_h_pt")
            if w_h and s_h and abs(w_h - s_h) > max(2.0, s_h * 0.15):
                issues.append("height_diff")
            w_pos = w.get("run_position_hp")
            s_pos = s.get("run_position_hp")
            if isinstance(w_pos, int) and isinstance(s_pos, int) and abs(w_pos - s_pos) > 3:
                issues.append("baseline_diff")
            wf = (w.get("ole") or {}).get("mtef", {}).get("fonts", [])
            sf = (s.get("ole") or {}).get("mtef", {}).get("fonts", [])
            if wf != sf:
                issues.append("fonts_diff")
            wh = (w.get("ole") or {}).get("mtef", {}).get("mtef_hex", "")
            sh = (s.get("ole") or {}).get("mtef", {}).get("mtef_hex", "")
            if wh != sh:
                issues.append("mtef_diff")

        pairs.append(
            {
                "index": i + 1,
                "web_context": w.get("context") if w else None,
                "std_context": s.get("context") if s else None,
                "web_size_pt": (
                    f"{w.get('style_width_pt')}x{w.get('style_height_pt')}" if w else None
                ),
                "std_size_pt": (
                    f"{s.get('style_width_pt')}x{s.get('style_height_pt')}" if s else None
                ),
                "web_pos_hp": w.get("run_position_hp") if w else None,
                "std_pos_hp": s.get("run_position_hp") if s else None,
                "web_media": (w.get("media") or {}).get("type") if w else None,
                "std_media": (s.get("media") or {}).get("type") if s else None,
                "web_progid": w.get("progid") if w else None,
                "std_progid": s.get("progid") if s else None,
                "web_mtef_len": (w.get("ole") or {}).get("mtef", {}).get("mtef_len") if w else None,
                "std_mtef_len": (s.get("ole") or {}).get("mtef", {}).get("mtef_len") if s else None,
                "issues": issues,
            }
        )
    return pairs


def _dump_omml_engine_source() -> dict:
    info = {"dists": [], "files": {}}
    budget = 150_000
    for dist in importlib.metadata.distributions():
        dname = dist.metadata.get("Name") or ""
        if "omml" not in dname.lower():
            continue
        info["dists"].append({"name": dname, "version": dist.version})
        for f in dist.files or []:
            rel = str(f)
            if not rel.endswith(".py") or "__pycache__" in rel or budget <= 0:
                continue
            full_p = dist.locate_file(f)
            try:
                if full_p.is_file() and full_p.stat().st_size < 100_000:
                    txt = full_p.read_text("utf-8", "replace")
                    chunk = txt[: min(25_000, budget)]
                    info["files"][rel] = chunk
                    budget -= len(chunk)
            except Exception:
                pass
    return info


COMPARE_HTML = r"""<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>So sánh 2 file: Web Convert vs MathType chuẩn</title>
  <style>
    * { box-sizing: border-box; font-family: system-ui, -apple-system, "Segoe UI", sans-serif; }
    body { margin: 0; background: #f1f5f9; color: #0f172a; padding: 20px 16px; }
    .card { max-width: 900px; margin: 0 auto; background: #fff; border-radius: 16px; padding: 26px; box-shadow: 0 10px 28px rgba(15,23,42,.08); }
    h1 { margin: 0 0 8px; font-size: 1.38rem; }
    p.sub { margin: 0 0 18px; color: #475569; font-size: .94rem; line-height: 1.5; }
    .grid { display: grid; gap: 12px; }
    .slot { border: 2px dashed #cbd5e1; border-radius: 12px; padding: 14px 16px; background: #f8fafc; }
    .slot.ok { border-color: #2563eb; background: #eff6ff; }
    .slot label { display: block; font-weight: 600; font-size: .93rem; margin-bottom: 6px; }
    .slot .hint { font-size: .82rem; color: #64748b; margin-top: 4px; }
    .opts { margin-top: 14px; display: grid; gap: 8px; font-size: .88rem; color: #334155; }
    .opts label { display: flex; gap: 8px; align-items: flex-start; cursor: pointer; }
    .btns { display: flex; flex-wrap: wrap; gap: 10px; margin-top: 16px; }
    button { padding: 11px 16px; border: 0; border-radius: 10px; background: #2563eb; color: #fff; font-size: .95rem; font-weight: 600; cursor: pointer; }
    button:hover:not(:disabled) { background: #1d4ed8; }
    button:disabled { background: #94a3b8; cursor: not-allowed; }
    button.sec { background: #334155; }
    button.sec:hover:not(:disabled) { background: #1e293b; }
    .msg { margin-top: 14px; font-size: .91rem; line-height: 1.45; }
    .err { color: #b91c1c; background: #fef2f2; padding: 10px 12px; border-radius: 10px; border: 1px solid #fecaca; }
    .summary { margin-top: 18px; display: none; }
    .stats { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 10px; margin-bottom: 14px; }
    .stat { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; padding: 10px 12px; font-size: .86rem; }
    .stat b { display: block; font-size: 1.15rem; color: #0f172a; margin-top: 2px; }
    table { width: 100%; border-collapse: collapse; font-size: .82rem; margin-top: 8px; }
    th, td { border: 1px solid #e2e8f0; padding: 6px 8px; text-align: left; vertical-align: top; }
    th { background: #f1f5f9; font-weight: 600; }
    .wrap { overflow-x: auto; max-height: 360px; overflow-y: auto; border: 1px solid #e2e8f0; border-radius: 10px; }
    .tag { display: inline-block; background: #fef3c7; color: #92400e; padding: 1px 6px; border-radius: 6px; margin: 1px 2px 1px 0; font-size: .75rem; }
    .tag.bad { background: #fee2e2; color: #991b1b; }
    .tag.good { background: #dcfce7; color: #166534; }
    pre { margin-top: 14px; background: #0f172a; color: #e2e8f0; padding: 12px; border-radius: 10px; max-height: 320px; overflow: auto; white-space: pre-wrap; font-size: .76rem; display: none; }
  </style>
</head>
<body>
  <div class="card">
    <h1>So sánh trọn bộ: File Web Convert vs File chuẩn MathType</h1>
    <p class="sub">Tải lên 2 file <strong>.docx</strong> có cùng danh sách công thức Toán THCS (để đúng thứ tự câu càng dễ đối chiếu). Nếu còn giữ file Word gốc trước khi chuyển đổi, thầy/cô tải thêm ở ô thứ 3 để mình đọc trọn cả đầu vào lẫn đầu ra.</p>

    <div class="grid">
      <div class="slot" id="slotWeb">
        <label>1. File do Web Convert trả về (bắt buộc, đuôi .docx)</label>
        <input type="file" id="webFile" accept=".docx" />
        <div class="hint">Ví dụ: <code>cong_thuc_thcs_mathtype.docx</code></div>
      </div>

      <div class="slot" id="slotStd">
        <label>2. File chuẩn MathType (bắt buộc, đuôi .docx)</label>
        <input type="file" id="stdFile" accept=".docx" />
        <div class="hint">File do MathType thật tạo hoặc chuyển đổi trên Windows (cùng bộ công thức THCS).</div>
      </div>

      <div class="slot" id="slotOrig">
        <label>3. File Word gốc chứa công thức OMML (không bắt buộc)</label>
        <input type="file" id="origFile" accept=".docx" />
        <div class="hint">Nếu còn file gốc trước khi tải lên web, thêm vào sẽ giúp code bộ chuyển đổi sát hơn với mọi ký hiệu đặc thù.</div>
      </div>
    </div>

    <div class="opts">
      <label><input type="checkbox" id="incEngine" checked /> Kèm đầy đủ mã nguồn bộ chuyển đổi trên máy chủ (omml-converter)</label>
      <label><input type="checkbox" id="incMedia" checked /> Kèm mẫu ảnh WMF/EMF đầu tiên của file chuẩn (để đối chiếu cấu trúc ảnh gốc)</label>
    </div>

    <div class="btns">
      <button id="goBtn">So sánh 2 file &amp; Xuất báo cáo</button>
      <button id="dlBtn" class="sec" style="display:none;">Tải file báo cáo (.txt)</button>
      <button id="cpBtn" class="sec" style="display:none;">Copy toàn bộ kết quả</button>
    </div>

    <div class="msg" id="msg"></div>

    <div class="summary" id="summary">
      <div class="stats" id="stats"></div>
      <div class="wrap">
        <table id="pairTable">
          <thead>
            <tr>
              <th>#</th>
              <th>Nhãn ngữ cảnh (Web / Chuẩn)</th>
              <th>Kích thước (pt)</th>
              <th>Lệch dòng (pos)</th>
              <th>Ảnh</th>
              <th>ProgID</th>
              <th>MTEF (bytes)</th>
              <th>Điểm khác nhau</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>
    </div>

    <pre id="out"></pre>
  </div>

  <script>
    const webInput = document.getElementById('webFile');
    const stdInput = document.getElementById('stdFile');
    const origInput = document.getElementById('origFile');
    const goBtn = document.getElementById('goBtn');
    const dlBtn = document.getElementById('dlBtn');
    const cpBtn = document.getElementById('cpBtn');
    const msg = document.getElementById('msg');
    const summary = document.getElementById('summary');
    const statsDiv = document.getElementById('stats');
    const tbody = document.querySelector('#pairTable tbody');
    const out = document.getElementById('out');
    let lastJsonText = '';

    function bindSlot(input, slotId) {
      input.addEventListener('change', () => {
        document.getElementById(slotId).classList.toggle('ok', input.files.length > 0);
      });
    }
    bindSlot(webInput, 'slotWeb');
    bindSlot(stdInput, 'slotStd');
    bindSlot(origInput, 'slotOrig');

    function addStat(label, value) {
      const d = document.createElement('div');
      d.className = 'stat';
      const l = document.createElement('span');
      l.textContent = label;
      const b = document.createElement('b');
      b.textContent = value;
      d.appendChild(l);
      d.appendChild(b);
      statsDiv.appendChild(d);
    }

    function tdText(tr, text) {
      const td = document.createElement('td');
      td.textContent = text;
      tr.appendChild(td);
      return td;
    }

    goBtn.addEventListener('click', async () => {
      msg.className = 'msg';
      msg.textContent = '';
      summary.style.display = 'none';
      out.style.display = 'none';
      dlBtn.style.display = 'none';
      cpBtn.style.display = 'none';

      const wf = webInput.files[0];
      const sf = stdInput.files[0];
      const of = origInput.files[0];
      if (!wf || !sf) {
        msg.className = 'msg err';
        msg.textContent = 'Thầy/cô cần chọn đủ cả 2 file bắt buộc (File Web Convert và File chuẩn MathType).';
        return;
      }

      const fd = new FormData();
      fd.append('web_file', wf);
      fd.append('std_file', sf);
      if (of) fd.append('orig_file', of);
      fd.append('include_engine', document.getElementById('incEngine').checked ? '1' : '0');
      fd.append('include_sample_media', document.getElementById('incMedia').checked ? '1' : '0');

      goBtn.disabled = true;
      msg.textContent = 'Đang đọc và đối chiếu toàn bộ công thức trong 2 file...';

      try {
        const res = await fetch('/api/compare', { method: 'POST', body: fd });
        const text = await res.text();
        if (!res.ok) {
          let detail = text;
          try { detail = JSON.parse(text).detail || text; } catch {}
          throw new Error(detail);
        }
        const data = JSON.parse(text);
        lastJsonText = JSON.stringify(data, null, 2);

        statsDiv.innerHTML = '';
        addStat('Công thức file Web', `${data.web.object_count} (còn ${data.web.omml_count} OMML)`);
        addStat('Công thức file Chuẩn', `${data.std.object_count} (ProgID: ${data.std.progids.join(', ') || 'trống'})`);
        addStat('Số cặp đối chiếu', `${data.comparison.length}`);
        if (data.orig) {
          addStat('Công thức Word gốc', `${data.orig.omml_count} OMML`);
        }

        tbody.innerHTML = '';
        for (const p of data.comparison) {
          const tr = document.createElement('tr');
          tdText(tr, String(p.index));
          tdText(tr, `${p.web_context || '—'} / ${p.std_context || '—'}`);
          tdText(tr, `${p.web_size_pt || '—'} / ${p.std_size_pt || '—'}`);
          tdText(tr, `${p.web_pos_hp ?? '—'} / ${p.std_pos_hp ?? '—'}`);
          tdText(tr, `${p.web_media || '—'} / ${p.std_media || '—'}`);
          tdText(tr, `${p.web_progid || '—'} / ${p.std_progid || '—'}`);
          tdText(tr, `${p.web_mtef_len ?? '—'} / ${p.std_mtef_len ?? '—'}`);
          const tdIss = document.createElement('td');
          if (!p.issues.length) {
            const sp = document.createElement('span');
            sp.className = 'tag good';
            sp.textContent = 'khớp';
            tdIss.appendChild(sp);
          } else {
            for (const iss of p.issues) {
              const sp = document.createElement('span');
              sp.className = 'tag' + (iss.includes('missing') ? ' bad' : '');
              sp.textContent = iss;
              tdIss.appendChild(sp);
            }
          }
          tr.appendChild(tdIss);
          tbody.appendChild(tr);
        }

        summary.style.display = 'block';
        out.style.display = 'block';
        out.textContent = lastJsonText.slice(0, 6000) + (lastJsonText.length > 6000 ? '\n... (bấm Tải file báo cáo .txt để lấy trọn bộ)' : '');
        dlBtn.style.display = 'inline-block';
        cpBtn.style.display = 'inline-block';
        msg.textContent = `Xong! Dung lượng báo cáo: ${(lastJsonText.length / 1024).toFixed(1)} KB. Bấm "Tải file báo cáo (.txt)" rồi gửi file đó vào chat nhé.`;
      } catch (err) {
        msg.className = 'msg err';
        msg.textContent = 'Lỗi: ' + err.message;
      } finally {
        goBtn.disabled = false;
      }
    });

    dlBtn.addEventListener('click', () => {
      if (!lastJsonText) return;
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([lastJsonText], { type: 'text/plain;charset=utf-8' }));
      a.download = 'bao_cao_so_sanh_thcs.txt';
      a.click();
    });

    cpBtn.addEventListener('click', async () => {
      if (!lastJsonText) return;
      try {
        await navigator.clipboard.writeText(lastJsonText);
        cpBtn.textContent = 'Đã copy xong!';
        setTimeout(() => (cpBtn.textContent = 'Copy toàn bộ kết quả'), 2200);
      } catch {
        cpBtn.textContent = 'Hãy bấm nút Tải file báo cáo (.txt)';
      }
    });
  </script>
</body>
</html>"""


def register_compare_routes(app: FastAPI) -> None:
    app.router.routes = [
        r for r in app.router.routes
        if getattr(r, "path", None) not in ("/compare", "/api/compare")
    ]
    app.openapi_schema = None

    @app.get("/compare", response_class=HTMLResponse)
    def compare_page():
        return COMPARE_HTML

    @app.post("/api/compare")
    async def compare_two_files(
        web_file: UploadFile = File(...),
        std_file: UploadFile = File(...),
        orig_file: UploadFile | None = File(default=None),
        include_engine: str = Form("1"),
        include_sample_media: str = Form("1"),
    ):
        for label, fobj in (("File Web", web_file), ("File chuẩn", std_file)):
            if not (fobj.filename or "").lower().endswith(".docx"):
                raise HTTPException(
                    status_code=400, detail=f"{label} phải là định dạng Word .docx."
                )

        web_raw = await web_file.read()
        std_raw = await std_file.read()
        if len(web_raw) > MAX_UPLOAD_BYTES or len(std_raw) > MAX_UPLOAD_BYTES:
            raise HTTPException(status_code=413, detail="Mỗi file tối đa 15 MB.")

        try:
            web_rep = _analyze_docx(web_raw, web_file.filename or "web.docx", capture_ref_templates=False)
            std_rep = _analyze_docx(
                std_raw,
                std_file.filename or "std.docx",
                capture_ref_templates=(include_sample_media == "1"),
            )
            if include_sample_media != "1":
                # Van lay header OLE mau tu file chuan (khong lay anh base64)
                std_ref = _analyze_docx(std_raw, std_file.filename or "std.docx", capture_ref_templates=True)
                std_rep["reference_ole_streams"] = std_ref.get("reference_ole_streams", {})
        except zipfile.BadZipFile:
            raise HTTPException(status_code=400, detail="Một trong 2 file .docx bị hỏng hoặc không hợp lệ.")

        w_p = Counter(o["paragraph_index"] for o in web_rep["objects"])
        s_p = Counter(o["paragraph_index"] for o in std_rep["objects"])
        para_mismatches = [
            {"paragraph_index": p, "web_count": w_p[p], "std_count": s_p[p]}
            for p in sorted(set(w_p) | set(s_p))
            if w_p[p] != s_p[p]
        ]

        payload = {
            "mode": "two_file_compare",
            "web": web_rep,
            "std": std_rep,
            "para_mismatches": para_mismatches,
            "comparison": _build_pair_diffs(web_rep, std_rep),
        }

        if orig_file is not None and (orig_file.filename or ""):
            if not orig_file.filename.lower().endswith(".docx"):
                raise HTTPException(status_code=400, detail="File Word gốc phải có đuôi .docx.")
            orig_raw = await orig_file.read()
            if len(orig_raw) > MAX_UPLOAD_BYTES:
                raise HTTPException(status_code=413, detail="File Word gốc vượt quá 15 MB.")
            try:
                orig_rep = _analyze_docx(orig_raw, orig_file.filename, capture_ref_templates=False)
                payload["orig"] = {
                    "filename": orig_rep["filename"],
                    "omml_count": orig_rep["omml_count"],
                    "object_count": orig_rep["object_count"],
                    "omml_items": orig_rep["omml_items"],
                    "truncated_omml": orig_rep["truncated_omml"],
                }
            except zipfile.BadZipFile:
                raise HTTPException(status_code=400, detail="File Word gốc .docx bị hỏng.")

        if include_engine == "1":
            payload["engine"] = _dump_omml_engine_source()

        return JSONResponse(content=payload)