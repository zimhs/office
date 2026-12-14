"""바탕화면 탱크·기화기 스크린샷을 uproad CSV로 바꾼다."""
from __future__ import annotations

import csv
import os
import re
import subprocess
import unicodedata
from pathlib import Path

_BRANCHES = ("광주", "목포", "아산", "울산", "화성")
_BRANCH_FIX = {
    "마산": "아산",
    "야산": "아산",
    "아선": "아산",
    "물산": "울산",
    "율산": "울산",
    "올산": "울산",
    "움산": "울산",
    "광수": "광주",
    "목표": "목포",
    "화정": "화성",
}
_GAS = {
    "02": "O2",
    "O2": "O2",
    "0O2": "O2",
    "C02": "CO2",
    "CO2": "CO2",
    "COZ": "CO2",
    "N2": "N2",
    "LPG": "LPG",
    "AR": "Ar",
    "C2H4": "C2H4",
}
_TANK_HEADERS = (
    "지사,일련(제조)번호,품목,형식,저장부피 (L),저장무게 (kg),"
    "설계압력 (MPa),제조년월,사용구분,공유"
).split(",")
_VAP_HEADERS = (
    "지사,일련(제조)번호,형식,용량 (사양),설계압력 (MPa),제조년월,사용구분,공유"
).split(",")
# 헤더를 못 읽었을 때의 열 왼쪽 경계 (화면 비율)
_COL_FUDGE = {
    "지사": 0.0,
    "일련": -0.05,
    "품목": -0.02,
    "형식": -0.02,
    "부피": -0.01,
    "무게": -0.02,
    "용량": -0.03,
    "단위": -0.02,
    "압력": -0.03,
    "년월": -0.005,
    "사용": -0.03,
    "공유": -0.02,
}
_TANK_X = (
    ("지사", 0.00),
    ("일련", 0.07),
    ("품목", 0.28),
    ("형식", 0.35),
    ("부피", 0.43),
    ("무게", 0.51),
    ("압력", 0.59),
    ("년월", 0.70),
    ("사용", 0.78),
    ("공유", 0.92),
)
_VAP_X = (
    ("지사", 0.00),
    ("일련", 0.07),
    ("형식", 0.30),
    ("용량", 0.40),
    ("단위", 0.52),
    ("압력", 0.59),
    ("년월", 0.70),
    ("사용", 0.78),
    ("공유", 0.92),
)
_HEADER_WORDS = {
    "지사": "지사",
    "일련(제조)번호": "일련",
    "일련": "일련",
    "품목": "품목",
    "형식": "형식",
    "기화형식": "형식",
    "저장부피": "부피",
    "저장무게": "무게",
    "기화용량": "용량",
    "단위": "단위",
    "설계압력": "압력",
    "제조년월": "년월",
    "제조년윌": "년월",
    "사용구분": "사용",
    "공유": "공유",
}


def _nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text or "")


def _desktop_dir() -> Path:
    return Path.home() / "Desktop"


def _uproad_dir() -> Path | None:
    try:
        import drive_autoload

        found = drive_autoload.resolve_local_uproad_dir()
    except Exception:
        found = None
    if found:
        return Path(found)
    here = Path(__file__).resolve().parent
    for name in ("uproad ", "uproad"):
        path = here / name
        if path.is_dir():
            return path
    return None


def _ocr_binary() -> Path:
    cached = Path.home() / ".cache" / "dashboard" / "ocr_table"
    src = Path(__file__).resolve().parent / "equip_shot_ocr.swift"
    if cached.is_file() and cached.stat().st_mtime >= src.stat().st_mtime:
        return cached
    cached.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        ["swiftc", "-O", "-o", str(cached), str(src)],
        check=True,
        timeout=180,
    )
    return cached


def ocr_tokens(image: Path) -> list[tuple[float, float, float, str]]:
    """(x, y, width, text). y 는 위가 0."""
    binary = _ocr_binary()
    proc = subprocess.run(
        [str(binary), str(image)],
        check=True,
        capture_output=True,
        text=True,
        timeout=60,
    )
    tokens = []
    for line in proc.stdout.splitlines():
        parts = line.split("\t", 3)
        if len(parts) != 4:
            continue
        x, y, width, text = parts
        text = _nfc(text).strip()
        if text:
            tokens.append((float(x), float(y), float(width), text))
    return tokens


def _header_columns(tokens, fallback):
    labels = []
    for x, y, _w, text in tokens:
        if y > 0.05:
            continue
        key = _HEADER_WORDS.get(text.replace(" ", ""))
        if key and key not in {name for name, _x in labels}:
            labels.append((key, x))
    if len(labels) < 5:
        return list(fallback)
    shifted = []
    for name, left in labels:
        start = max(0.0, left + _COL_FUDGE.get(name, 0.0))
        shifted.append((name, start))
    shifted.sort(key=lambda item: item[1])
    return shifted


def _column_name(x: float, width: float, columns) -> str:
    chosen = columns[0][0]
    for name, left in columns:
        if left <= x + 0.008:
            chosen = name
        else:
            break
    return chosen


def _cluster_rows(tokens, ytol=0.014):
    items = sorted(tokens, key=lambda item: (item[1], item[0]))
    groups = []
    for x, y, width, text in items:
        if y < 0.045:
            continue
        if not groups or abs(y - groups[-1][0]) > ytol:
            groups.append([y, [(x, y, width, text)]])
        else:
            bucket = groups[-1]
            n = len(bucket[1])
            bucket[0] = (bucket[0] * n + y) / (n + 1)
            bucket[1].append((x, y, width, text))
    rows = []
    for anchor, cells in groups:
        cells.sort()
        rows.append((anchor, cells))
    return rows


def _clean_branch(text: str) -> str:
    raw = re.sub(r"[^가-힣]", "", text)
    if raw in _BRANCH_FIX:
        raw = _BRANCH_FIX[raw]
    if raw in _BRANCHES:
        return f"[{raw}]"
    for name in _BRANCHES:
        if name in raw:
            return f"[{name}]"
    return f"[{raw}]" if raw else ""


def _clean_gas(text: str) -> str:
    key = text.strip().upper().replace(" ", "")
    return _GAS.get(key, text.strip())


def _clean_shape(text: str) -> str:
    raw = text.replace(" ", "")
    if "온수" in raw:
        return "온수식"
    if "대기" in raw:
        return "대기식"
    if "횡" in raw:
        return "횡형"
    if "입" in raw or "밉" in raw:
        return "입형"
    return text.strip()


def _clean_status(text: str) -> str:
    raw = text.replace(" ", "")
    if "거래처" in raw or "사용중" in raw:
        return "거래처 사용중"
    if "유휴" in raw or "장비" in raw:
        return "유휴 장비"
    return text.strip()


def _split_stuck_date(pressure: str, made: str) -> tuple[str, str]:
    """설계압력 한 자리(1, 2)가 제조년월 앞에 붙는 경우."""
    for value in (made, pressure):
        matched = re.fullmatch(r"(\d)(\d{4}-\d{2})", value or "")
        if matched:
            return matched.group(1), matched.group(2)
    return pressure, made


def _clean_pressure(text: str) -> str:
    raw = text.strip().replace(" ", "").replace(",", ".").replace("?", "7")
    if raw.startswith("0."):
        raw = raw[1:]
    if re.fullmatch(r"\d{2}", raw) and int(raw) >= 20:
        # 2,3 이 23 으로 읽힌 경우. 15 처럼 두 자리 그대로인 값은 둔다.
        raw = raw[0] + "." + raw[1]
    if re.fullmatch(r"\d{3}", raw) and int(raw) > 20:
        # 2,3 이 231 로, 2,94 가 294 로 읽힌 경우
        if raw.endswith("1"):
            raw = raw[0] + "." + raw[1]
        else:
            raw = raw[0] + "." + raw[1:]
    return raw


def _clean_amount(text: str) -> str:
    raw = text.strip().replace(" ", "")
    raw = raw.replace("kg,/hr", "kg/hr").replace("Nms/hr", "Nm3/hr")
    raw = raw.replace("NM3/hr", "Nm3/hr").replace("NmS/hr", "Nm3/hr")
    raw = raw.replace("Nma/hr", "Nm3/hr").replace("Nm/hr", "Nm3/hr")
    if re.fullmatch(r"\d{1,3}\.\d{3}", raw):
        whole, frac = raw.split(".")
        raw = f"{int(whole + frac):,}"
    raw = re.sub(r"(\d)(kg/hr|Nm3/hr)", r"\1 \2", raw, flags=re.I)
    return raw


def _clean_serial(text: str) -> str:
    raw = re.sub(r"\s+", " ", text.strip().upper())
    raw = raw.replace("₩", "V").replace("—", "-").replace("–", "-")
    keep_space = " MC" in raw or "MC-" in raw and " " in raw
    compact = raw.replace(" ", "")
    compact = re.sub(r"(\d{4})-V\d-", r"\1-VN-", compact)
    compact = re.sub(r"^8Y-[WV]-", "BY-V-", compact)
    compact = re.sub(r"^1G8-", "IGS-", compact)
    compact = re.sub(r"^30-", "SO-", compact)
    compact = compact.replace("S0-", "SO-")
    compact = compact.replace("BV-C-", "BY-C-").replace("BV-S-", "BY-S-").replace("BV-V-", "BY-V-")
    compact = compact.replace("8Y-C-", "BY-C-").replace("GIC0-", "GICO-")
    compact = re.sub(r"^0S-", "DS-", compact)
    compact = re.sub(r"^05-", "DS-", compact)
    compact = re.sub(r"^B8(0\d{5})$", r"B\1", compact)
    compact = re.sub(r"^8Y-8-", "BY-V-", compact)
    compact = re.sub(r"^8S-", "BS-", compact)
    compact = re.sub(r"^US-18-", "US-08-", compact)
    compact = re.sub(r"^DS-18-", "DS-08-", compact)
    compact = re.sub(r"^(\d{4})-V-(\d{4})$", r"\1-VN-\2", compact)
    compact = re.sub(r"^(\d{4})-(?:913|V13|V11|51)-", r"\1-VN-", compact)
    compact = re.sub(r"(\d)\.(\d)", r"\1,\2", compact)
    compact = re.sub(r"^8(\d{6})$", r"B\1", compact)
    if keep_space and "MC" in raw:
        return re.sub(r"\s+", " ", raw.replace("₩", "V"))
    return compact


def _is_share(text: str) -> bool:
    return text.strip() in {"✓", "✔", "√", "☑", "V", "v", "Y", "True", "true"}


def _row_from_cells(cells, columns, kind: str) -> dict | None:
    bag: dict[str, list[str]] = {}
    for x, _y, width, text in cells:
        if text in {"(L)", "(kg)", "(MPa)", "공유"}:
            continue
        bag.setdefault(_column_name(x, width, columns), []).append(text)
    branch = _clean_branch("".join(bag.get("지사", [])))
    serial = _clean_serial(" ".join(bag.get("일련", [])))
    if not branch or not serial or "일련" in serial:
        return None
    if not re.search(r"[A-Z0-9]", serial):
        return None
    status = _clean_status("".join(bag.get("사용", [])))
    pressure, made = _split_stuck_date(
        _clean_pressure("".join(bag.get("압력", []))),
        "".join(bag.get("년월", [])).strip(),
    )
    if kind == "tank":
        return {
            "지사": branch,
            "일련(제조)번호": serial,
            "품목": _clean_gas("".join(bag.get("품목", []))),
            "형식": _clean_shape("".join(bag.get("형식", []))),
            "저장부피 (L)": _clean_amount("".join(bag.get("부피", []))),
            "저장무게 (kg)": _clean_amount("".join(bag.get("무게", []))),
            "설계압력 (MPa)": pressure or "1",
            "제조년월": made,
            "사용구분": status,
            "공유": "True",
        }
    capacity = " ".join(bag.get("용량", []) + bag.get("단위", [])).strip()
    capacity = _clean_amount(capacity.replace(" ", ""))
    stuck = re.match(r"^(.*?hr)(\d+(?:\.\d+)?)$", capacity.replace(" ", ""), re.I)
    if stuck and not pressure:
        capacity = _clean_amount(stuck.group(1))
        pressure = _clean_pressure(stuck.group(2))
    return {
        "지사": branch,
        "일련(제조)번호": _clean_serial("".join(bag.get("일련", []))),
        "형식": _clean_shape("".join(bag.get("형식", []))),
        "용량 (사양)": capacity,
        "설계압력 (MPa)": pressure,
        "제조년월": made,
        "사용구분": status,
        "공유": "True",
    }


def _serial_key(serial: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", serial.upper())


def _better(old: dict, new: dict) -> dict:
    """같은 제조번호면 글자가 더 온전한 쪽을 남기고, 빈 칸은 다른 쪽에서 채운다."""
    old_s = old.get("일련(제조)번호", "")
    new_s = new.get("일련(제조)번호", "")
    old_score = len(re.findall(r"[A-Z]", old_s))
    new_score = len(re.findall(r"[A-Z]", new_s))
    base, extra = (new, old) if new_score > old_score else (old, new)
    return _fill_empty(base, extra)


def _fill_empty(base: dict, extra: dict) -> dict:
    out = dict(base)
    for key, value in extra.items():
        if key.startswith("_"):
            continue
        if not str(out.get(key) or "").strip() and str(value or "").strip():
            out[key] = value
    return out


def rows_from_tokens(tokens, kind: str) -> list[dict]:
    fallback = _TANK_X if kind == "tank" else _VAP_X
    columns = _header_columns(tokens, fallback)
    rows = []
    for _anchor, cells in _cluster_rows(tokens):
        row = _row_from_cells(cells, columns, kind)
        if not row:
            continue
        serial_y = None
        for x, y, width, _text in cells:
            if _column_name(x, width, columns) == "일련":
                serial_y = y
                break
        row["_y"] = serial_y if serial_y is not None else _anchor
        rows.append(row)
    return rows


def dedupe_rows(rows: list[dict]) -> list[dict]:
    kept: list[dict] = []
    index: dict[str, int] = {}
    for row in rows:
        key = _serial_key(row.get("일련(제조)번호", ""))
        if not key:
            continue
        src = row.get("_src") or ""
        if key in index:
            prev = kept[index[key]]
            chosen = _better(prev, row)
            sources = set(prev.get("_sources") or [])
            sources.update(row.get("_sources") or [])
            if src:
                sources.add(src)
            chosen["_sources"] = sources
            kept[index[key]] = chosen
            continue
        row = dict(row)
        row["_sources"] = set(row.get("_sources") or [])
        if src:
            row["_sources"].add(src)
        index[key] = len(kept)
        kept.append(row)
    # 같은 화면에는 없고 지사·형식·용량·제조년월이 같으며 번호가 한 글자만 다르면
    # 두 스크린샷이 겹친 같은 장비다. 같은 화면에 같이 있는 이웃 번호는 남긴다.
    drop = set()
    keys = list(index)
    for i, key_a in enumerate(keys):
        for key_b in keys[i + 1 :]:
            if key_a in drop or key_b in drop:
                continue
            if _edit_distance(key_a, key_b) != 1:
                continue
            row_a = kept[index[key_a]]
            row_b = kept[index[key_b]]
            if not _same_overlap(row_a, row_b):
                continue
            src_a = row_a.get("_sources") or set()
            src_b = row_b.get("_sources") or set()
            if src_a & src_b:
                continue
            keep_b = max(src_b or {""}) > max(src_a or {""})
            keep_key, drop_key = (key_b, key_a) if keep_b else (key_a, key_b)
            kept[index[keep_key]] = _fill_empty(kept[index[keep_key]], kept[index[drop_key]])
            drop.add(drop_key)
    if not drop:
        return kept
    return [row for row in kept if _serial_key(row.get("일련(제조)번호", "")) not in drop]


def _same_overlap(left: dict, right: dict) -> bool:
    if left.get("지사") != right.get("지사"):
        return False
    if (left.get("제조년월") or "") != (right.get("제조년월") or ""):
        return False
    for field in ("형식", "용량 (사양)", "품목", "저장부피 (L)"):
        a = left.get(field) or ""
        b = right.get(field) or ""
        if a and b and a != b:
            return False
    return True


def _edit_distance(a: str, b: str) -> int:
    if abs(len(a) - len(b)) > 2:
        return 9
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[-1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def _desktop_images(names: tuple[str, ...]) -> list[Path]:
    desk = _desktop_dir()
    if not desk.is_dir():
        return []
    wanted = {_nfc(name) for name in names}
    found = []
    for path in desk.iterdir():
        if not path.is_file():
            continue
        if _nfc(path.name) in wanted:
            found.append(path)
    found.sort(key=lambda path: _nfc(path.name))
    return found


def _repair_blank_pressure(image: Path, rows: list[dict]) -> None:
    """한 글자 설계압력은 전체 화면 OCR에서 빠진다. 칸만 잘라 다시 읽는다."""
    try:
        from PIL import Image, ImageOps
    except ImportError:
        return
    for row in rows:
        if str(row.get("설계압력 (MPa)") or "").strip():
            continue
        y = row.get("_y")
        if y is None:
            continue
        value = ""
        for shift in (0.0, 0.004):
            value = _read_pressure_cell(image, float(y) + shift, Image, ImageOps)
            if value:
                break
        if value:
            row["설계압력 (MPa)"] = value


def _read_pressure_cell(image: Path, y: float, image_cls, image_ops) -> str:
    im = image_cls.open(image).convert("RGB")
    width, height = im.size
    crop = im.crop(
        (
            int(width * 0.62),
            max(0, int((y - 0.014) * height)),
            int(width * 0.695),
            min(height, int((y + 0.014) * height)),
        )
    )
    if crop.width < 4 or crop.height < 4:
        return ""
    enlarged = crop.resize((crop.width * 4, crop.height * 4), image_cls.Resampling.LANCZOS)
    enlarged = image_ops.expand(enlarged, border=48, fill="white")
    tmp = Path.home() / ".cache" / "dashboard" / "pressure_cell.png"
    tmp.parent.mkdir(parents=True, exist_ok=True)
    enlarged.save(tmp)
    for _x, _y, _width, text in ocr_tokens(tmp):
        cleaned = _clean_pressure(text)
        if re.fullmatch(r"[123](?:\.\d{1,2})?", cleaned):
            return cleaned
    return ""


def _write_csv(path: Path, headers: list[str], rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, "") for key in headers})
    os.replace(tmp, path)


def _convert(kind: str, names: tuple[str, ...], headers: list[str], dest_name: str, dest: Path | None):
    images = _desktop_images(names)
    if not images:
        return {"ok": True, "skipped": True, "rows": 0, "images": []}
    rows: list[dict] = []
    try:
        for image in images:
            parsed = rows_from_tokens(ocr_tokens(image), kind)
            if kind == "vaporizer":
                _repair_blank_pressure(image, parsed)
            for row in parsed:
                row["_src"] = _nfc(image.name)
                rows.append(row)
    except Exception as exc:
        return {"ok": False, "error": f"스크린샷을 읽지 못했습니다. {exc}"}
    rows = dedupe_rows(rows)
    if not rows:
        return {"ok": False, "error": "스크린샷에서 재고 행을 찾지 못했습니다. PNG는 그대로 두었습니다."}
    folder = Path(dest).parent if dest else _uproad_dir()
    target = Path(dest) if dest else (folder / dest_name if folder else None)
    if target is None:
        return {"ok": False, "error": "uproad 폴더를 찾지 못했습니다."}
    _write_csv(target, headers, rows)
    removed = []
    for image in images:
        try:
            image.unlink()
            removed.append(image.name)
        except OSError:
            pass
    return {
        "ok": True,
        "skipped": False,
        "rows": len(rows),
        "dest": str(target),
        "removed": removed,
        "images": [image.name for image in images],
    }


def prepare_tank_csv(dest: Path | None = None) -> dict:
    return _convert("tank", ("탱크.png",), _TANK_HEADERS, "탱크.csv", dest)


def prepare_vaporizer_csv(dest: Path | None = None) -> dict:
    return _convert(
        "vaporizer",
        ("기화기1.png", "기화기2.png", "기화기.png"),
        _VAP_HEADERS,
        "기화기.csv",
        dest,
    )
