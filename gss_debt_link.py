"""GSS 매출입집계 엑셀을 채권.csv로 맞춘다.

ERP는 매출·수금 구분을 01·02 행에 두고, 금액은 바로 아래 거래처 행에 둔다.
구분만 한 칸 내린 뒤 01·02 행을 지운다.
"""
from __future__ import annotations

import os
import re
import unicodedata
from pathlib import Path

import pandas as pd

_LABELS = ("이월", "매출", "수금", "잔액")
_SHIFT = {"매출", "수금"}
_CODE = re.compile(r"^\d{1,2}$")
_MONTH = re.compile(r"^(\d{1,2})월$")
_DATE_STAMP = re.compile(r"^\d{4}-\d{2}-\d{2}")


def _text(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    if text.lower() in {"nan", "none"}:
        return ""
    return text


def _header_index(frame: pd.DataFrame) -> int | None:
    limit = min(40, len(frame))
    for index in range(limit):
        cells = {_text(value) for value in frame.iloc[index].tolist()}
        if "거래처" in cells and "구분" in cells:
            return index
    return None


def _keep_columns(headers: list[str]) -> list[int]:
    kept: list[tuple[int, int, str]] = []
    for index, header in enumerate(headers):
        if header in {"거래처", "구분"}:
            kept.append((0 if header == "거래처" else 1, index, header))
            continue
        month = _MONTH.fullmatch(header)
        if month:
            kept.append((10 + int(month.group(1)), index, header))
    kept.sort()
    return [index for _order, index, _name in kept]


def _shift_gubun(labels: list[str]) -> list[str]:
    """매출·수금만 한 칸 아래로. 아래에서 올려 두 번 밀리지 않게 한다."""
    moved = list(labels)
    for index in range(len(moved) - 2, -1, -1):
        if moved[index] in _SHIFT:
            moved[index + 1] = moved[index]
            moved[index] = ""
    return moved


def _number(value):
    text = _text(value).replace(",", "")
    if not text or text == "-":
        return 0
    try:
        number = float(text)
    except ValueError:
        return 0
    if number.is_integer():
        return int(number)
    return number


def clean_gss_debt_frame(raw: pd.DataFrame) -> pd.DataFrame:
    """매출입집계 시트를 거래처·구분·1월~12월 표로 만든다."""
    header_at = _header_index(raw)
    if header_at is None:
        return pd.DataFrame(columns=["거래처", "구분"])
    headers = [_text(value) for value in raw.iloc[header_at].tolist()]
    columns = _keep_columns(headers)
    if len(columns) < 2:
        return pd.DataFrame(columns=["거래처", "구분"])
    body = raw.iloc[header_at + 1 :, columns].copy()
    body.columns = [headers[index] for index in columns]
    labels = _shift_gubun([_text(value) for value in body["구분"].tolist()])
    body["구분"] = labels
    client = body["거래처"].map(_text)
    code_row = client.map(lambda name: bool(_CODE.fullmatch(name)))
    body = body.loc[~code_row].copy()
    body["거래처"] = body["거래처"].map(_text)
    body = body.loc[body["구분"].isin(_LABELS)].copy()
    body = body.loc[~body["거래처"].map(lambda name: bool(_DATE_STAMP.match(name)))].copy()
    body = body.loc[body["거래처"].astype(bool)].copy()
    month_cols = [name for name in body.columns if _MONTH.fullmatch(name)]
    for name in month_cols:
        body[name] = body[name].map(_number)
    ordered = ["거래처", "구분", *month_cols]
    return body.loc[:, ordered].reset_index(drop=True)


def read_gss_table(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        last_error = None
        for encoding in ("utf-8-sig", "cp949", "euc-kr", "utf-8"):
            try:
                return pd.read_csv(path, header=None, encoding=encoding, dtype=object)
            except UnicodeDecodeError as exc:
                last_error = exc
        raise last_error or UnicodeDecodeError("utf-8", b"", 0, 1, "csv")
    if suffix == ".xls":
        return pd.read_excel(path, header=None, dtype=object, engine="xlrd")
    return pd.read_excel(path, header=None, dtype=object)


def _nfc(name: str) -> str:
    return unicodedata.normalize("NFC", name)


def work_folders() -> list[Path]:
    """윈도우 바탕화면 업무 폴더. Drive에 동기화된 경로를 포함한다."""
    found: list[Path] = []
    home = Path.home()
    cloud = home / "Library" / "CloudStorage"
    if cloud.is_dir():
        for drive in cloud.iterdir():
            if not drive.name.startswith("GoogleDrive-"):
                continue
            other = drive / "다른 컴퓨터"
            if not other.is_dir():
                continue
            for computer in other.iterdir():
                desk = computer / "Desktop"
                if not desk.is_dir():
                    continue
                for child in desk.iterdir():
                    if child.is_dir() and _nfc(child.name) == "업무":
                        found.append(child)
    local = home / "Desktop" / "업무"
    if local.is_dir():
        found.append(local)
    unique: list[Path] = []
    seen = set()
    for path in found:
        key = str(path)
        if key not in seen:
            seen.add(key)
            unique.append(path)
    return unique


def _export_files(folder: Path) -> list[Path]:
    files: list[Path] = []
    try:
        children = list(folder.iterdir())
    except OSError:
        return files
    for path in children:
        if path.is_file() and path.suffix.lower() in {".xls", ".xlsx", ".csv"}:
            if path.name.startswith("~$") or _nfc(path.name) == "채권.csv":
                continue
            files.append(path)
    return files


def debt_csv_path() -> Path:
    from drive_autoload import resolve_local_uproad_dir

    root = resolve_local_uproad_dir()
    if not root:
        raise FileNotFoundError("uproad 폴더를 찾지 못했습니다.")
    return Path(root) / "채권.csv"


def write_debt_csv(frame: pd.DataFrame, dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_suffix(dest.suffix + ".tmp")
    frame.to_csv(tmp, index=False, encoding="utf-8-sig")
    os.replace(tmp, dest)


def find_work_file(stem: str, folders: list[Path] | None = None) -> Path | None:
    """업무 폴더에서 psal2600_1 처럼 이름이 같은 파일. 뒤에 시각이 붙은 것도 받는다."""
    want = _nfc(stem)
    matches: list[Path] = []
    for folder in folders if folders is not None else work_folders():
        for path in _export_files(folder):
            name = _nfc(path.stem)
            if name == want or name.startswith(want + " "):
                matches.append(path)
    if not matches:
        return None
    exact = [path for path in matches if _nfc(path.stem) == want]
    pool = exact or matches
    return max(pool, key=lambda path: path.stat().st_mtime)


def prepare_debt_csv(dest: Path | None = None, source: Path | None = None) -> dict:
    """업무의 psal2600_1 을 정리해 채권.csv 를 덮어쓴다."""
    src = source or find_work_file("psal2600_1")
    if src is None or not src.is_file():
        return {"ok": False, "error": "업무 폴더에 psal2600_1 이 없습니다."}
    try:
        frame = clean_gss_debt_frame(read_gss_table(src))
    except Exception as exc:
        return {"ok": False, "source": str(src), "error": f"채권 엑셀을 읽지 못했습니다. {exc}"}
    if frame.empty or "이월" not in set(frame["구분"]):
        return {"ok": False, "source": str(src), "error": "psal2600_1 에서 매출입집계 표를 찾지 못했습니다."}
    target = dest or debt_csv_path()
    write_debt_csv(frame, target)
    return {
        "ok": True,
        "source": str(src),
        "dest": str(target),
        "rows": int(len(frame)),
        "clients": int(frame["거래처"].nunique()),
    }


_SALES_RANGE = re.compile(r"(20\d{2})\s*년\s*(\d{1,2})\s*월")


def sales_csv_name(raw: pd.DataFrame) -> str:
    blob = "\n".join(_text(value) for value in raw.iloc[:8].to_numpy().ravel())
    found = _SALES_RANGE.search(blob)
    if not found:
        return ""
    return f"{found.group(1)}{int(found.group(2)):02d}.csv"


def uproad_dir() -> Path:
    from drive_autoload import resolve_local_uproad_dir

    root = resolve_local_uproad_dir()
    if not root:
        raise FileNotFoundError("uproad 폴더를 찾지 못했습니다.")
    return Path(root)


def prepare_sales_csv(dest_dir: Path | None = None, source: Path | None = None) -> dict:
    """업무의 psal2100_11 을 그 달 매출 CSV로 바꿔 uproad에 둔다."""
    src = source or find_work_file("psal2100_11")
    if src is None or not src.is_file():
        return {"ok": False, "error": "업무 폴더에 psal2100_11 이 없습니다."}
    try:
        raw = read_gss_table(src)
    except Exception as exc:
        return {"ok": False, "source": str(src), "error": f"매출 엑셀을 읽지 못했습니다. {exc}"}
    name = sales_csv_name(raw)
    if not name:
        return {"ok": False, "source": str(src), "error": "매출 파일에서 년월을 찾지 못했습니다."}
    folder = dest_dir or uproad_dir()
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / name
    tmp = target.with_suffix(target.suffix + ".tmp")
    raw.to_csv(tmp, index=False, header=False, encoding="utf-8-sig")
    os.replace(tmp, target)
    return {"ok": True, "source": str(src), "dest": str(target), "name": name}


def prepare_address_csv(dest: Path | None = None, source: Path | None = None) -> dict:
    """업무의 주소.xls 를 주소.csv 로 바꿔 uproad에 둔다."""
    src = source or find_work_file("주소")
    if src is None or not src.is_file():
        return {"ok": False, "error": "업무 폴더에 주소.xls 가 없습니다."}
    try:
        raw = read_gss_table(src)
    except Exception as exc:
        return {"ok": False, "source": str(src), "error": f"주소 엑셀을 읽지 못했습니다. {exc}"}
    head = "\n".join(_text(value) for value in raw.iloc[:8].to_numpy().ravel())
    if "주소" not in head or ("사업체명" not in head and "거래처" not in head):
        return {"ok": False, "source": str(src), "error": "주소.xls 에서 사업체명·주소 칸을 찾지 못했습니다."}
    target = dest or (uproad_dir() / "주소.csv")
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.with_suffix(target.suffix + ".tmp")
    raw.to_csv(tmp, index=False, header=False, encoding="utf-8-sig")
    os.replace(tmp, target)
    return {"ok": True, "source": str(src), "dest": str(target), "name": "주소.csv"}
