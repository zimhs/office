"""GSS 매출입집계 엑셀을 채권.csv로 맞춘다.

ERP는 매출·수금 구분을 01·02 행에 두고, 금액은 바로 아래 거래처 행에 둔다.
구분만 한 칸 내린 뒤 01·02 행을 지운다.
"""
from __future__ import annotations

import os
import re
import subprocess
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


def newest_export(folders: list[Path] | None = None) -> Path | None:
    files: list[Path] = []
    for folder in folders if folders is not None else work_folders():
        files.extend(_export_files(folder))
    if not files:
        return None
    return max(files, key=lambda path: path.stat().st_mtime)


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


def open_stardesk() -> bool:
    try:
        subprocess.Popen(["open", "-a", "StarDesk"])
    except OSError:
        return False
    return True


def sync_latest_debt(dest: Path | None = None, source: Path | None = None, launch: bool = True) -> dict:
    """업무 폴더의 최신 엑셀로 채권.csv를 덮어쓰고 StarDesk를 연다."""
    opened = open_stardesk() if launch else False
    src = source or newest_export()
    if src is None or not src.is_file():
        return {
            "ok": False,
            "opened": opened,
            "error": "업무 폴더에 엑셀이 없습니다. GSS에서 엑셀을 받은 뒤 다시 누르세요.",
        }
    try:
        frame = clean_gss_debt_frame(read_gss_table(src))
    except Exception as exc:
        return {"ok": False, "opened": opened, "source": str(src), "error": f"엑셀을 읽지 못했습니다. {exc}"}
    if frame.empty or "이월" not in set(frame["구분"]):
        return {
            "ok": False,
            "opened": opened,
            "source": str(src),
            "error": "매출입집계 표가 아닙니다. 업무 폴더의 다른 파일을 확인하세요.",
        }
    target = dest or debt_csv_path()
    write_debt_csv(frame, target)
    return {
        "ok": True,
        "opened": opened,
        "source": str(src),
        "dest": str(target),
        "rows": int(len(frame)),
        "clients": int(frame["거래처"].nunique()),
    }
