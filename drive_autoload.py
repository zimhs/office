"""Google Drive「dashboard 복사본」→ uploaded_cache 자동 로드.

맥: Drive 마운트에서 최신 파일을 캐시로 복사 (프로세스당 1회).
클라우드: Drive 경로가 없으면 no-op — 배포에 포함된 uploaded_cache 시드를 사용.
API 키·일지 원본 등은 복사하지 않음.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import time
from typing import Any, Dict, List, Optional, Tuple

try:
    from worklog_remote_sync import _sha256_file
except Exception:
    _sha256_file = None  # type: ignore

try:
    from data_freshness_lock import (
        copy_file_if_newer,
        generation_from_file,
        prune_annual_if_monthly,
        restore_locked_latest,
        write_bytes_if_newer,
    )
except Exception:  # pragma: no cover
    copy_file_if_newer = None  # type: ignore
    generation_from_file = None  # type: ignore
    prune_annual_if_monthly = None  # type: ignore
    restore_locked_latest = None  # type: ignore
    write_bytes_if_newer = None  # type: ignore

DRIVE_COPY_NAME = "dashboard 복사본"

# Drive 루트 파일명 → (캐시 상대경로, 선택적 name.txt 내용)
_CACHE_MAP: Tuple[Tuple[str, str, Optional[str]], ...] = (
    ("주소.csv", "address.csv", None),
    ("업체대분류.csv", "industry.csv", None),
    ("채권.csv", "debt.csv", None),
    ("탱크.csv", "tank_cache.dat", "탱크.csv"),
    ("기화기.csv", "vaporizer_cache.dat", "기화기.csv"),
    ("통합탱크재고.csv", "integrated_cache.dat", "통합탱크재고.csv"),
    ("추가사업장.json", "client_extra_sites.json", None),
    ("메일연락처.csv", "price_increase/mail_contacts.csv", None),
    ("방문할일.json", "visit_calendar/store.json", None),
    ("시장조사_직접입력.json", "market_research/manual_entries.json", None),
)

_SALES_NAME_RE = re.compile(r"^20\d{2}(\d{2})?\.csv$", re.IGNORECASE)

# 연간+월별 동시 존재 시 연간(YYYY.csv) 제외용 — app.py dedupe와 맞춤
_SKIP_ANNUAL_IF_MONTHLY = True

_DONE = False

# 사이드바에서 올린 채권은 Drive 자동로드가 예전 파일로 덮지 못하게 스탬프로 보호
DEBT_CACHE_REL = "debt.csv"
DEBT_UPLOAD_STAMP = ".debt_upload_stamp.json"


def _file_sha256(path: str) -> str:
    if _sha256_file is not None:
        try:
            got = _sha256_file(path) or ""
            if got:
                return str(got)
        except Exception:
            pass
    try:
        h = hashlib.sha256()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b""):
                h.update(chunk)
        return h.hexdigest()
    except OSError:
        return ""


def write_debt_upload_stamp(cache_dir: str, sha256: str) -> None:
    """업로드한 채권 바이트 지문을 남겨 Drive가 예전 파일로 덮지 못하게 한다."""
    if not cache_dir or not sha256:
        return
    try:
        os.makedirs(cache_dir, exist_ok=True)
        payload = {"sha256": str(sha256), "ts": time.time()}
        path = os.path.join(cache_dir, DEBT_UPLOAD_STAMP)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        os.replace(tmp, path)
    except OSError:
        pass


def read_debt_upload_stamp(cache_dir: str) -> Dict[str, Any]:
    path = os.path.join(cache_dir, DEBT_UPLOAD_STAMP)
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and data.get("sha256"):
            return data
    except (OSError, TypeError, ValueError):
        pass
    return {}


def _file_md5(path: str) -> str:
    try:
        h = hashlib.md5()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b""):
                h.update(chunk)
        return h.hexdigest()
    except OSError:
        return ""


def local_debt_upload_should_keep(
    cache_dir: str,
    *,
    drive_src: Optional[str] = None,
    remote_ts: float = 0.0,
    remote_md5: str = "",
) -> bool:
    """로컬 debt.csv가 방금 올린 본이고 Drive가 더 오래되면 True (덮어쓰기 금지).

    Cloud 시드 파일은 배포 시각만 새고 내용은 9월까지인 경우가 있다.
    Drive 채권이 더 늦은 달이면 그 시각과 상관없이 받는다.
    """
    dst = os.path.join(cache_dir, DEBT_CACHE_REL)
    if not os.path.isfile(dst):
        return False
    stamp = read_debt_upload_stamp(cache_dir)
    local_sha = _file_sha256(dst)
    stamped = bool(stamp and stamp.get("sha256") and stamp.get("sha256") == local_sha)
    local_month = 0
    drive_month = 0
    if generation_from_file is not None:
        try:
            local_month = int(generation_from_file(dst, kind="debt", name="debt.csv")[0] or 0)
        except Exception:
            local_month = 0
        if drive_src and os.path.isfile(drive_src):
            try:
                drive_month = int(
                    generation_from_file(drive_src, kind="debt", name="채권.csv")[0] or 0
                )
            except Exception:
                drive_month = 0
            if drive_month > local_month:
                return False
    remote_md5 = str(remote_md5 or "").strip().lower()
    if remote_md5:
        local_md5 = _file_md5(dst).lower()
        if local_md5 and local_md5 == remote_md5:
            return True
        if stamped:
            stamp_ts = float(stamp.get("ts") or 0.0)
            if stamp_ts >= float(remote_ts or 0.0) - 1.0:
                return True
        return False
    drive_mtime = 0.0
    if drive_src and os.path.isfile(drive_src):
        try:
            drive_mtime = float(os.path.getmtime(drive_src))
        except OSError:
            drive_mtime = 0.0
    try:
        local_mtime = float(os.path.getmtime(dst))
    except OSError:
        local_mtime = 0.0
    other_ts = max(float(remote_ts or 0.0), drive_mtime)
    if stamped:
        stamp_ts = float(stamp.get("ts") or 0.0)
        # 업로드 시각이 Drive 파일보다 같거나 더 최근이면 로컬 유지
        if stamp_ts >= other_ts - 1.0:
            return True
        # Drive가 업로드 이후 더 최신이면(다른 기기) 허용
        return False
    # 스탬프 없어도 로컬이 Drive보다 분명 더 최신이면 유지.
    # 단, Drive가 더 늦은 달이면 위에서 이미 받지 않도록 막았다.
    if other_ts > 0 and local_mtime > other_ts + 1.0:
        return True
    return False


def resolve_drive_dashboard_copy() -> Optional[str]:
    """Google Drive「내 드라이브/dashboard 복사본/uproad」절대경로."""
    home = os.path.expanduser("~")
    cloud = os.path.join(home, "Library", "CloudStorage")
    if not os.path.isdir(cloud):
        return None
    try:
        names = os.listdir(cloud)
    except OSError:
        return None
    for name in names:
        if not name.startswith("GoogleDrive"):
            continue
        root = os.path.join(cloud, name)
        for drive_label in ("내 드라이브", "My Drive"):
            base = os.path.join(root, drive_label, DRIVE_COPY_NAME)
            if os.path.isdir(base):
                # 💡 [핵심 수정] dashboard 복사본 폴더 안에 uproad 폴더를 만들고 최종 목적지로 지정!
                uproad_dir = os.path.join(base, "uproad")
                try:
                    os.makedirs(uproad_dir, exist_ok=True)
                    return uproad_dir
                except OSError:
                    return base
    return None


def _atomic_copy(src: str, dst: str) -> bool:
    parent = os.path.dirname(dst)
    if parent:
        os.makedirs(parent, exist_ok=True)
    tmp = dst + ".uploading"
    try:
        shutil.copy2(src, tmp)
        os.replace(tmp, dst)
        return True
    except Exception:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except Exception:
            pass
        try:
            shutil.copy2(src, dst)
            return True
        except Exception:
            return False


def _should_replace(src: str, dst: str) -> bool:
    if not os.path.isfile(src):
        return False
    if not os.path.isfile(dst):
        return True
    try:
        ss, sd = os.stat(src), os.stat(dst)
        if ss.st_size != sd.st_size:
            return True
        # Drive가 같거나 더 최신이면 갱신
        return ss.st_mtime >= sd.st_mtime - 1.0
    except OSError:
        return True


def _cache_differs_from_drive(src: str, dst: str) -> bool:
    """캐시→Drive 푸시 시 변경 여부 (크기·시간·내용 해시)."""
    if not os.path.isfile(src):
        return False
    if not os.path.isfile(dst):
        return True
    try:
        if os.path.getsize(src) != os.path.getsize(dst):
            return True
        if abs(os.path.getmtime(src) - os.path.getmtime(dst)) >= 1.0:
            return True
    except OSError:
        return True
    if _sha256_file is not None:
        try:
            local_sha = _sha256_file(src) or ""
            drive_sha = _sha256_file(dst) or ""
            if local_sha and drive_sha and local_sha != drive_sha:
                return True
        except Exception:
            return True
    return False


def _list_drive_sales(drive_root: str) -> List[str]:
    names = []
    try:
        for n in os.listdir(drive_root):
            if _SALES_NAME_RE.match(n) and os.path.isfile(os.path.join(drive_root, n)):
                names.append(n)
    except OSError:
        return []
    if not _SKIP_ANNUAL_IF_MONTHLY:
        return sorted(names)
    by_year: Dict[str, List[str]] = {}
    for n in names:
        m = re.match(r"^(20\d{2})(\d{2})?\.csv$", n, re.I)
        if not m:
            continue
        by_year.setdefault(m.group(1), []).append(n)
    keep = set()
    for y, grp in by_year.items():
        monthlies = [n for n in grp if re.match(rf"^{y}\d{{2}}\.csv$", n, re.I)]
        annuals = [n for n in grp if re.match(rf"^{y}\.csv$", n, re.I)]
        if monthlies:
            keep.update(monthlies)
        else:
            keep.update(annuals)
    return sorted(keep)


def resolve_local_uproad_dir(app_root: Optional[str] = None) -> Optional[str]:
    """프로젝트의 uproad 폴더. Finder에선 uproad, 디스크엔 끝 공백(uproad )일 수 있음.

    app_root를 주면 그 폴더만 본다. 없으면 앱 위치·cwd를 찾는다.
    """
    candidates: List[str] = []
    if app_root:
        candidates.append(app_root)
    else:
        candidates.append(os.path.dirname(os.path.abspath(__file__)))
        try:
            candidates.append(os.getcwd())
        except OSError:
            pass
    seen: set[str] = set()
    for root in candidates:
        root = os.path.abspath(root)
        if root in seen:
            continue
        seen.add(root)
        exact = os.path.join(root, "uproad")
        if os.path.isdir(exact):
            return exact
        try:
            for name in os.listdir(root):
                if name.strip() == "uproad" and os.path.isdir(os.path.join(root, name)):
                    return os.path.join(root, name)
        except OSError:
            continue
    return None


def _find_named_file(folder: str, want_name: str) -> Optional[str]:
    """NFC·앞뒤 공백을 무시하고 파일명을 찾는다 (맥 한글 파일명)."""
    import unicodedata

    direct = os.path.join(folder, want_name)
    if os.path.isfile(direct):
        return direct
    want_n = unicodedata.normalize("NFC", want_name).strip()
    try:
        for name in os.listdir(folder):
            if unicodedata.normalize("NFC", name).strip() != want_n:
                continue
            path = os.path.join(folder, name)
            if os.path.isfile(path):
                return path
    except OSError:
        pass
    return None


def _list_local_uproad_sales(folder: str) -> List[Tuple[str, str]]:
    """매출 CSV. 파일명 앞 공백(예: ' 202609.csv')은 정규화해서 가져온다."""
    dest_to_src: Dict[str, str] = {}
    try:
        for name in os.listdir(folder):
            dest = name.strip()
            if not _SALES_NAME_RE.match(dest):
                continue
            src = os.path.join(folder, name)
            if os.path.isfile(src):
                dest_to_src[dest] = src
    except OSError:
        return []
    kept = set(_list_drive_sales_from_names(list(dest_to_src)))
    return [(dest, dest_to_src[dest]) for dest in sorted(kept) if dest in dest_to_src]


def _list_drive_sales_from_names(names: List[str]) -> List[str]:
    if not _SKIP_ANNUAL_IF_MONTHLY:
        return sorted(names)
    by_year: Dict[str, List[str]] = {}
    for n in names:
        m = re.match(r"^(20\d{2})(\d{2})?\.csv$", n, re.I)
        if not m:
            continue
        by_year.setdefault(m.group(1), []).append(n)
    keep = set()
    for y, grp in by_year.items():
        monthlies = [n for n in grp if re.match(rf"^{y}\d{{2}}\.csv$", n, re.I)]
        annuals = [n for n in grp if re.match(rf"^{y}\.csv$", n, re.I)]
        if monthlies:
            keep.update(monthlies)
        else:
            keep.update(annuals)
    return sorted(keep)


_SIDEBAR_SLOTS: Dict[str, Tuple[str, str, Optional[str], Optional[str]]] = {
    "address": ("주소.csv", "address.csv", None, None),
    "industry": ("업체대분류.csv", "industry.csv", None, None),
    "debt": ("채권.csv", "debt.csv", None, "debt"),
    "tank": ("탱크.csv", "tank_cache.dat", "탱크.csv", None),
    "vaporizer": ("기화기.csv", "vaporizer_cache.dat", "기화기.csv", None),
    "integrated": ("통합탱크재고.csv", "integrated_cache.dat", "통합탱크재고.csv", None),
}


def _connected_data_roots() -> List[str]:
    """로컬 uproad → Drive 복사본/uproad 순."""
    roots: List[str] = []
    local = resolve_local_uproad_dir()
    if local and os.path.isdir(local):
        roots.append(local)
    drive = resolve_drive_dashboard_copy()
    if drive and os.path.isdir(drive) and drive not in roots:
        roots.append(drive)
    return roots


def _source_freshness_key(path: str, *, kind: str, name: str) -> Tuple[int, int, int]:
    """같은 이름 파일이 여러 경로에 있으면 내용 세대(기간·종료일·크기)로 고른다.

    mtime 은 Drive 복사가 덮어써서 최신처럼 보이므로 쓰지 않는다.
    채권은 같은 달 재업로드 시 금액·크기가 줄 수 있으므로 last_month 만 쓴다.
    (금액 합으로 고르면 Drive 옛 큰 파일이 로컬 수정본을 덮는다.)
    """
    if not path or not os.path.isfile(path):
        return (0, 0, 0)
    if generation_from_file is not None:
        try:
            gen = generation_from_file(path, kind=kind, name=name)
            if kind == "debt":
                return (int(gen[0] or 0), 0, 0)
            # 같은 달이면 출력 시각이 헤더 종료일(월말 31일)보다 우선.
            stamp = int(gen[3] or 0) if len(gen) > 3 else 0
            return (
                int(gen[0] or 0),
                stamp,
                int(gen[1] or 0),
                int(gen[2] or 0),
            )
        except Exception:
            pass
    try:
        return (0, 0, int(os.path.getsize(path) or 0))
    except OSError:
        return (0, 0, 0)


def _prefer_newer_source(
    current: Optional[str],
    candidate: str,
    *,
    kind: str,
    name: str,
) -> str:
    if not current or not os.path.isfile(current):
        return candidate
    if not candidate or not os.path.isfile(candidate):
        return current
    # 채권: 더 늦은 달만 교체. 같은 달이면 먼저 잡은 경로(로컬 uproad) 유지.
    # Drive 옛 파일이 금액 합만 크다고 이기면 업로드·수정본이 이전값으로 되돌아간다.
    if kind == "debt":
        cur_m = _source_freshness_key(current, kind=kind, name=name)[0]
        cand_m = _source_freshness_key(candidate, kind=kind, name=name)[0]
        if cand_m > cur_m:
            return candidate
        return current
    if _source_freshness_key(candidate, kind=kind, name=name) > _source_freshness_key(
        current, kind=kind, name=name
    ):
        return candidate
    return current


def load_sidebar_slot_from_connected_path(
    slot: str,
    cache_dir: str = "./uploaded_cache",
) -> dict:
    """사이드바 칸 하나: 연결된 uproad/Drive 경로 파일을 캐시로 가져온다."""
    os.makedirs(cache_dir, exist_ok=True)
    roots = _connected_data_roots()
    if not roots:
        return {
            "ok": False,
            "copied": [],
            "source": None,
            "slot": slot,
            "error": "연결된 경로 없음 (dashboard/uproad 또는 Drive 복사본)",
        }
    if restore_locked_latest is not None:
        restore_locked_latest(cache_dir)

    if slot == "sales":
        sales_dir = os.path.join(cache_dir, "sales")
        os.makedirs(sales_dir, exist_ok=True)
        dest_to_src: Dict[str, str] = {}
        src_root = ""
        for root in roots:
            for dest, src in _list_local_uproad_sales(root):
                chosen = _prefer_newer_source(
                    dest_to_src.get(dest), src, kind="sales", name=dest
                )
                dest_to_src[dest] = chosen
                if chosen == src:
                    src_root = root
        if not dest_to_src:
            return {
                "ok": False,
                "copied": [],
                "source": roots[0],
                "slot": slot,
                "error": "경로에 매출 CSV(20xx.csv) 없음",
            }
        copied: List[str] = []
        blocked = 0
        for dest, src in dest_to_src.items():
            dst = os.path.join(sales_dir, dest)
            if copy_file_if_newer is not None:
                wrote, reason = copy_file_if_newer(
                    src, dst, cache_dir, kind="sales", name=dest
                )
                if wrote:
                    copied.append(dest)
                elif reason == "blocked_older":
                    blocked += 1
                elif reason == "same":
                    copied.append(dest)
            elif _atomic_copy(src, dst):
                copied.append(dest)
        if prune_annual_if_monthly is not None:
            prune_annual_if_monthly(sales_dir)
        return {
            "ok": True,
            "copied": copied,
            "blocked": blocked,
            "source": src_root or roots[0],
            "slot": slot,
        }

    spec = _SIDEBAR_SLOTS.get(slot)
    if not spec:
        return {"ok": False, "copied": [], "slot": slot, "error": f"알 수 없는 칸: {slot}"}
    src_name, rel, name_txt, kind = spec
    src = None
    src_root = ""
    for root in roots:
        found = _find_named_file(root, src_name)
        if not found:
            continue
        if kind in ("debt", "sales"):
            chosen = _prefer_newer_source(src, found, kind=kind, name=src_name)
            if chosen == found:
                src = found
                src_root = root
        else:
            src = found
            src_root = root
            break
    if not src:
        return {
            "ok": False,
            "copied": [],
            "source": roots[0],
            "slot": slot,
            "error": f"경로에 {src_name} 없음",
        }
    dst = os.path.join(cache_dir, rel)
    # 사이드바 업로드 직후 스탬프된 채권은 Drive/옛 경로 불러오기로 덮지 않음
    if (
        rel == DEBT_CACHE_REL
        and src
        and local_debt_upload_should_keep(cache_dir, drive_src=src)
    ):
        try:
            local_sha = _file_sha256(dst)
            src_sha = _file_sha256(src)
        except Exception:
            local_sha, src_sha = "", "x"
        if local_sha and src_sha and local_sha != src_sha:
            return {
                "ok": True,
                "copied": [],
                "blocked": 1,
                "source": src_root,
                "slot": slot,
                "note": (
                    f"방금 업로드한 채권을 유지했습니다. "
                    f"경로 {src_name} 이 다르거나 예전본이라 덮지 않았습니다."
                ),
            }
    wrote = False
    reason = ""
    # 로컬 uproad 불러오기는 사용자가 명시한 적용 — 같은 달 수정본(금액↓)도 강제 반영
    _local_up = resolve_local_uproad_dir()
    _force_local = bool(
        kind in ("debt", "sales")
        and _local_up
        and src
        and os.path.abspath(src).startswith(os.path.abspath(_local_up) + os.sep)
    )
    if kind in ("debt", "sales") and copy_file_if_newer is not None:
        wrote, reason = copy_file_if_newer(
            src, dst, cache_dir, kind=kind, name=src_name, force=_force_local
        )
        if not wrote and reason == "same":
            wrote = True
    else:
        wrote = _atomic_copy(src, dst)
        reason = "wrote" if wrote else "write_failed"
    if not wrote:
        if reason == "blocked_older":
            return {
                "ok": True,
                "copied": [],
                "blocked": 1,
                "source": src_root,
                "slot": slot,
                "note": f"{src_name} 은 잠긴 최신본보다 예전이라 유지했습니다.",
            }
        return {
            "ok": False,
            "copied": [],
            "source": src_root,
            "slot": slot,
            "error": f"{src_name} 복사 실패",
        }
    if name_txt:
        try:
            with open(dst + "_name.txt", "w", encoding="utf-8") as f:
                f.write(name_txt)
        except Exception:
            pass
    if rel == DEBT_CACHE_REL:
        sha = _file_sha256(dst)
        if sha:
            write_debt_upload_stamp(cache_dir, sha)
    return {
        "ok": True,
        "copied": [src_name],
        "source": src_root,
        "slot": slot,
    }


def sync_local_uproad_into_cache(
    cache_dir: str = "./uploaded_cache",
    *,
    uproad_dir: Optional[str] = None,
    include_worklog: bool = True,
    force_apply: bool = False,
) -> dict:
    """로컬 dashboard/uproad → uploaded_cache. 동기화 버튼의 로컬 기준 경로.

    force_apply: 사이드바 수동 동기화. 잠금을 건너뛰고 uproad 파일을 최신으로 적용.
    """
    src_root = uproad_dir or resolve_local_uproad_dir()
    if not src_root or not os.path.isdir(src_root):
        return {
            "ok": False,
            "skipped": True,
            "copied": [],
            "source": src_root,
            "error": "로컬 uproad 폴더 없음 (Desktop/dashboard/uproad)",
        }

    copied: List[str] = []
    try:
        os.makedirs(cache_dir, exist_ok=True)
        sales_dir = os.path.join(cache_dir, "sales")
        os.makedirs(sales_dir, exist_ok=True)

        if restore_locked_latest is not None:
            restore_locked_latest(cache_dir)

        for src_name, rel, name_txt in _CACHE_MAP:
            src = _find_named_file(src_root, src_name)
            if not src:
                continue
            dst = os.path.join(cache_dir, rel)
            if rel == DEBT_CACHE_REL and copy_file_if_newer is not None:
                wrote, reason = copy_file_if_newer(
                    src, dst, cache_dir, kind="debt", name=src_name, force=force_apply
                )
                if not wrote:
                    continue
            elif not _atomic_copy(src, dst):
                continue
            copied.append(src_name)
            if name_txt:
                try:
                    with open(dst + "_name.txt", "w", encoding="utf-8") as f:
                        f.write(name_txt)
                except Exception:
                    pass
            if rel == DEBT_CACHE_REL:
                sha = _file_sha256(dst)
                if sha:
                    write_debt_upload_stamp(cache_dir, sha)

        wanted_sales = _list_local_uproad_sales(src_root)
        if wanted_sales:
            for dest, src in wanted_sales:
                dst = os.path.join(sales_dir, dest)
                if copy_file_if_newer is not None:
                    wrote, _reason = copy_file_if_newer(
                        src, dst, cache_dir, kind="sales", name=dest, force=force_apply
                    )
                    if wrote:
                        copied.append(f"sales/{dest}")
                elif _atomic_copy(src, dst):
                    copied.append(f"sales/{dest}")
            if prune_annual_if_monthly is not None:
                for gone in prune_annual_if_monthly(sales_dir):
                    copied.append(f"-sales/{gone}")

        if include_worklog:
            copied.extend(
                _copy_worklog_tree(
                    os.path.join(src_root, "worklog"),
                    os.path.join(cache_dir, "worklog"),
                    force=force_apply,
                )
            )
        mr_src = os.path.join(src_root, _MR_UPLOAD_DRIVE)
        if not os.path.isdir(mr_src):
            mr_src = os.path.join(src_root, "market_research", "uploads")
        copied.extend(
            _copy_market_research_uploads(
                mr_src,
                os.path.join(cache_dir, "market_research", "uploads"),
                force=force_apply,
            )
        )

        return {
            "ok": True,
            "skipped": False,
            "copied": copied,
            "source": src_root,
            "checked": len(copied),
        }
    except Exception as e:
        return {
            "ok": False,
            "skipped": False,
            "copied": copied,
            "source": src_root,
            "error": str(e),
        }


def sync_drive_copy_into_cache(
    cache_dir: str = "./uploaded_cache",
    *,
    force_refresh: bool = False,
    include_worklog: bool = True,
    protect_newer_local: bool = True,
) -> dict:
    """Drive 복사본 → uploaded_cache. 프로세스당 1회 (force_refresh 시 항상 Drive 우선).

    protect_newer_local: 사이드바에서 올린 채권(debt.csv)이 Drive보다 최신이면 덮지 않음.
    수동「가져오기」만 False.

    Returns:
        {ok, source, copied: [..], skipped: bool, error?}
    """
    global _DONE
    if _DONE and not force_refresh:
        return {"ok": True, "skipped": True, "copied": [], "source": None}

    drive_root = resolve_drive_dashboard_copy()
    if not drive_root:
        return {
            "ok": True,
            "skipped": True,
            "copied": [],
            "source": None,
            "note": "Drive 복사본 없음(클라우드·시드 캐시 사용)",
        }

    _DONE = True
    copied: List[str] = []
    try:
        os.makedirs(cache_dir, exist_ok=True)
        sales_dir = os.path.join(cache_dir, "sales")
        os.makedirs(sales_dir, exist_ok=True)
        if restore_locked_latest is not None:
            restore_locked_latest(cache_dir)

        for src_name, rel, name_txt in _CACHE_MAP:
            src = os.path.join(drive_root, src_name)
            dst = os.path.join(cache_dir, rel)
            if (
                protect_newer_local
                and rel == DEBT_CACHE_REL
                and local_debt_upload_should_keep(cache_dir, drive_src=src)
            ):
                continue
            if not os.path.isfile(src):
                continue
            if rel == DEBT_CACHE_REL and copy_file_if_newer is not None:
                wrote, _reason = copy_file_if_newer(
                    src,
                    dst,
                    cache_dir,
                    kind="debt",
                    name=src_name,
                    allow_same=False,
                )
                if not wrote:
                    continue
            else:
                if not force_refresh and not _should_replace(src, dst):
                    continue
                if not _atomic_copy(src, dst):
                    continue
            copied.append(src_name)
            if name_txt:
                try:
                    with open(dst + "_name.txt", "w", encoding="utf-8") as f:
                        f.write(name_txt)
                except Exception:
                    pass

        wanted_sales = _list_drive_sales(drive_root)
        # 매출: 더 최신 월별만 반영. 소스에 없는 최신 월별은 지우지 않음.
        if wanted_sales:
            for sn in wanted_sales:
                src = os.path.join(drive_root, sn)
                dst = os.path.join(sales_dir, sn)
                if copy_file_if_newer is not None:
                    wrote, _reason = copy_file_if_newer(
                        src,
                        dst,
                        cache_dir,
                        kind="sales",
                        name=sn,
                        allow_same=False,
                    )
                    if wrote:
                        copied.append(f"sales/{sn}")
                elif force_refresh or _should_replace(src, dst):
                    if _atomic_copy(src, dst):
                        copied.append(f"sales/{sn}")
            if prune_annual_if_monthly is not None:
                for gone in prune_annual_if_monthly(sales_dir):
                    copied.append(f"-sales/{gone}")

        if include_worklog:
            copied.extend(
                _copy_worklog_tree(
                    os.path.join(drive_root, "worklog"),
                    os.path.join(cache_dir, "worklog"),
                    force=force_refresh,
                )
            )
        copied.extend(
            _copy_market_research_uploads(
                os.path.join(drive_root, _MR_UPLOAD_DRIVE),
                os.path.join(cache_dir, "market_research", "uploads"),
                force=force_refresh,
            )
        )

        return {
            "ok": True,
            "skipped": False,
            "copied": copied,
            "source": drive_root,
        }
    except Exception as e:
        return {
            "ok": False,
            "skipped": False,
            "copied": copied,
            "source": drive_root,
            "error": str(e),
        }


def sync_dashboard_copy_on_boot(
    cache_dir: str = "./uploaded_cache",
    *,
    force_refresh: bool = True,
    include_worklog: bool = False,
    protect_newer_local: bool = True,
) -> dict:
    """재시작·재부팅 시 dashboard 복사본/uproad 최신 데이터 로드.

    맥: Drive Desktop 마운트 / Cloud: Drive API (drive_remote_fetch).
    Cloud 부트: force_refresh=False·include_worklog=False 로 CSV만 빠르게 확인.
    사이드바에서 올린 채권은 protect_newer_local=True 이면 Drive 옛 파일로 덮지 않음.
    """
    local_root = resolve_drive_dashboard_copy()
    if local_root:
        drive_res = sync_drive_copy_into_cache(
            cache_dir,
            force_refresh=force_refresh,
            include_worklog=include_worklog,
            protect_newer_local=protect_newer_local,
        )
        # Drive 복사본이 늦을 수 있어, 맥 Desktop/uproad 저장소가 있으면 그다음 반영.
        uproad_res = sync_local_uproad_into_cache(
            cache_dir, include_worklog=include_worklog
        )
        out = dict(drive_res) if isinstance(drive_res, dict) else {
            "ok": True,
            "copied": [],
            "source": local_root,
        }
        copied = list(out.get("copied") or [])
        if isinstance(uproad_res, dict) and uproad_res.get("ok") and not uproad_res.get("skipped"):
            copied.extend(uproad_res.get("copied") or [])
            out["local_uproad"] = uproad_res.get("source")
        out["copied"] = copied
        return out
    try:
        from drive_remote_fetch import sync_drive_copy_from_remote

        return sync_drive_copy_from_remote(
            cache_dir,
            force_refresh=force_refresh,
            include_worklog=include_worklog,
            protect_newer_local=protect_newer_local,
        )
    except Exception as e:
        return {
            "ok": False,
            "skipped": True,
            "copied": [],
            "source": None,
            "error": str(e),
        }


def sync_cache_to_drive_copy(cache_dir: str = "./uploaded_cache", *, force: bool = False) -> dict:
    """맥 uploaded_cache → Drive「dashboard 복사본」(업로드 반영).

    Google Drive 데스크톱이 클라우드로 올리면 아이패드 Drive 폴더에도 보임.
    Streamlit Cloud 시드는 별도 git push가 필요.

    force=True: 사이드바 수동 동기화 — 내용이 같아도 캐시 기준으로 Drive에 덮어씀.
    """
    drive_root = resolve_drive_dashboard_copy()
    if not drive_root:
        return {
            "ok": False,
            "skipped": True,
            "copied": [],
            "checked": 0,
            "source": None,
            "error": "Drive「dashboard 복사본」경로 없음",
        }

    copied: List[str] = []
    checked = 0
    try:
        sales_dir = os.path.join(cache_dir, "sales")

        for drive_name, rel, _name_txt in _CACHE_MAP:
            src = os.path.join(cache_dir, rel)
            dst = os.path.join(drive_root, drive_name)
            if not os.path.isfile(src):
                continue
            checked += 1
            if not force and not _cache_differs_from_drive(src, dst):
                continue
            if _atomic_copy(src, dst):
                copied.append(drive_name)

        if os.path.isdir(sales_dir):
            cache_sales = []
            try:
                cache_sales = [
                    n
                    for n in os.listdir(sales_dir)
                    if n.endswith(".csv") and _SALES_NAME_RE.match(n)
                ]
            except OSError:
                cache_sales = []
            cache_set = set(cache_sales)
            for sn in sorted(cache_sales):
                src = os.path.join(sales_dir, sn)
                dst = os.path.join(drive_root, sn)
                if not os.path.isfile(src):
                    continue
                checked += 1
                if not force and not _cache_differs_from_drive(src, dst):
                    continue
                if _atomic_copy(src, dst):
                    copied.append(sn)
            # 연간 YYYY.csv 만 정리. 월별 최신(202609 등)은 캐시에 없어도 Drive에서 지우지 않음.
            if prune_annual_if_monthly is not None:
                for gone in prune_annual_if_monthly(drive_root):
                    copied.append(f"-{gone}")
            else:
                try:
                    for n in os.listdir(drive_root):
                        m = re.match(r"^(20\d{2})\.csv$", n, re.I)
                        if not m:
                            continue
                        year = m.group(1)
                        has_monthly = any(
                            re.match(rf"^{year}\d{{2}}\.csv$", x, re.I)
                            for x in cache_set
                        )
                        if not has_monthly:
                            continue
                        try:
                            os.remove(os.path.join(drive_root, n))
                            copied.append(f"-{n}")
                        except Exception:
                            pass
                except OSError:
                    pass

        copied.extend(
            _copy_worklog_tree(
                os.path.join(cache_dir, "worklog"),
                os.path.join(drive_root, "worklog"),
                force=force,
            )
        )
        copied.extend(
            _copy_market_research_uploads(
                os.path.join(cache_dir, "market_research", "uploads"),
                os.path.join(drive_root, _MR_UPLOAD_DRIVE),
                force=force,
            )
        )

        return {
            "ok": True,
            "skipped": False,
            "copied": copied,
            "checked": checked,
            "source": drive_root,
        }
    except Exception as e:
        return {
            "ok": False,
            "skipped": False,
            "copied": copied,
            "checked": checked,
            "source": drive_root,
            "error": str(e),
        }


_WORKLOG_DAY_RE = re.compile(r"^20\d{2}-\d{2}-\d{2}\.xlsx$")
_WL_SYNC_DONE = False


def resolve_drive_worklog_dir() -> Optional[str]:
    """Drive「dashboard 복사본/worklog」— 맥·아이패드 공통 업무일지 폴더."""
    root = resolve_drive_dashboard_copy()
    if not root:
        return None
    path = os.path.join(root, "worklog")
    try:
        os.makedirs(path, exist_ok=True)
        return path
    except OSError:
        return None


def _is_worklog_day_file(name: str) -> bool:
    if not name or not name.endswith(".xlsx"):
        return False
    if name == "template.xlsx" or name.startswith("_preview_") or "_인쇄" in name:
        return False
    return bool(_WORKLOG_DAY_RE.match(name))


_MR_UPLOAD_DRIVE = "시장조사업로드"
_MR_SKIP = (".pkl", ".sig")


def _copy_tree_filtered(
    src_root: str,
    dst_root: str,
    *,
    skip_suffixes: Tuple[str, ...] = (),
    force: bool = False,
    label: str = "",
) -> List[str]:
    copied: List[str] = []
    if not src_root or not os.path.isdir(src_root):
        return copied
    for dirpath, dirnames, filenames in os.walk(src_root):
        dirnames[:] = [d for d in dirnames if not str(d).startswith(".")]
        for fn in filenames:
            if not fn or str(fn).startswith("."):
                continue
            if any(str(fn).endswith(suf) for suf in skip_suffixes):
                continue
            src = os.path.join(dirpath, fn)
            if not os.path.isfile(src):
                continue
            rel = os.path.relpath(src, src_root)
            dst = os.path.join(dst_root, rel)
            if not force and not _should_replace(src, dst):
                continue
            if _atomic_copy(src, dst):
                copied.append(f"{label}/{rel}" if label else rel)
    return copied


def _worklog_deleted_isos(local_dir: str) -> set:
    """로컬에서 삭제한 업무일지 날짜(ISO). Drive 복사가 되살리지 않게 쓴다."""
    try:
        from worklog_remote_sync import _load_deleted_days

        return set(_load_deleted_days(local_dir).keys())
    except Exception:
        return set()


def _purge_deleted_worklog_days_local(
    local_dir: str,
    *,
    deleted_isos: Optional[set] = None,
) -> List[str]:
    """삭제 목록 날짜가 일자파일·월별시트로 되살아난 경우 로컬/대상에서 다시 제거."""
    removed: List[str] = []
    deleted = set(deleted_isos) if deleted_isos is not None else _worklog_deleted_isos(local_dir)
    if not deleted:
        return removed
    for iso in sorted(deleted):
        day_path = os.path.join(local_dir, f"{iso}.xlsx")
        if os.path.isfile(day_path):
            try:
                os.remove(day_path)
                removed.append(f"-worklog/{iso}.xlsx")
            except OSError:
                pass
        try:
            from datetime import date as _date

            from worklog_tab import delete_worklog_archive_sheet_at

            d = _date.fromisoformat(iso)
            # 캐시 안 일지 + Desktop/Drive 아카이브 모두 정리
            candidates: List[str] = []
            cache_month = os.path.join(local_dir, "일지", str(d.year), f"{d.month}월.xlsx")
            candidates.append(cache_month)
            try:
                from worklog_tab import worklog_archive_month_path

                mp = worklog_archive_month_path(d, create_year=False)
                if mp:
                    candidates.append(mp)
            except Exception:
                pass
            drive_arch = resolve_drive_worklog_archive_dir(d.year)
            if drive_arch:
                candidates.append(os.path.join(drive_arch, f"{d.month}월.xlsx"))
            seen: set[str] = set()
            for month_p in candidates:
                ap = os.path.abspath(month_p)
                if ap in seen or not os.path.isfile(month_p):
                    continue
                seen.add(ap)
                got = delete_worklog_archive_sheet_at(month_p, d)
                if got:
                    removed.append(f"-worklog/일지/{d.year}/{d.month}월.xlsx#{d.day}")
        except Exception:
            pass
    return removed


def _copy_worklog_tree(src_root: str, dst_root: str, *, force: bool = False) -> List[str]:
    copied: List[str] = []
    if not src_root or not os.path.isdir(src_root):
        return copied
    os.makedirs(dst_root, exist_ok=True)
    # Drive↔캐시 어느 쪽이든 삭제 목록(보통 캐시)을 존중
    deleted_isos = _worklog_deleted_isos(dst_root) | _worklog_deleted_isos(src_root)
    try:
        names = os.listdir(src_root)
    except OSError:
        names = []
    for name in names:
        if not _is_worklog_day_file(name) and name != "template.xlsx":
            continue
        iso = name.replace(".xlsx", "") if name.endswith(".xlsx") else name
        if name != "template.xlsx" and iso in deleted_isos:
            # 삭제된 날짜는 Drive에 남아 있어도 로컬로 가져오지 않음
            continue
        src = os.path.join(src_root, name)
        dst = os.path.join(dst_root, name)
        if not os.path.isfile(src):
            continue
        if not force and not _should_replace(src, dst):
            continue
        if _atomic_copy(src, dst):
            copied.append(f"worklog/{name}")
    arch = os.path.join(src_root, "일지")
    if os.path.isdir(arch):
        copied.extend(
            _copy_tree_filtered(arch, os.path.join(dst_root, "일지"), force=force, label="worklog/일지")
        )
    # 삭제된 일자 파일만 캐시에서 뺀다. 월별 xlsx는 업무일지 「저장」에서만 쓴다.
    for iso in deleted_isos:
        leftover = os.path.join(dst_root, f"{iso}.xlsx")
        if os.path.isfile(leftover):
            try:
                os.remove(leftover)
                copied.append(f"-worklog/{iso}.xlsx")
            except OSError:
                pass
    return copied


def _copy_market_research_uploads(src_root: str, dst_root: str, *, force: bool = False) -> List[str]:
    return _copy_tree_filtered(
        src_root,
        dst_root,
        skip_suffixes=_MR_SKIP,
        force=force,
        label="시장조사업로드",
    )


def resolve_drive_worklog_archive_dir(year: Optional[int] = None) -> Optional[str]:
    """Drive worklog/일지[/YYYY] — 월별xlsx를 맥·클라우드 Drive로 공유."""
    root = resolve_drive_worklog_dir()
    if not root:
        return None
    path = os.path.join(root, "일지")
    if year is not None:
        path = os.path.join(path, str(int(year)))
    try:
        os.makedirs(path, exist_ok=True)
        return path
    except OSError:
        return None


def sync_worklog_bidirectional(
    local_dir: str = "./uploaded_cache/worklog",
    *,
    force: bool = False,
) -> dict:
    """로컬 uploaded_cache/worklog ↔ Drive dashboard 복사본/worklog.

    일자 파일: 한쪽만 있으면 복사. 양쪽이 다르면 conflicts에 넣고 자동 덮어쓰지 않음.
    맥: Drive 마운트로 양방향. 클라우드: Drive 경로 없으면 skipped.
    """
    global _WL_SYNC_DONE
    if _WL_SYNC_DONE and not force:
        return {
            "ok": True,
            "skipped": True,
            "copied": [],
            "conflicts": [],
            "source": None,
        }
    drive_dir = resolve_drive_worklog_dir()
    if not drive_dir:
        _WL_SYNC_DONE = True
        return {
            "ok": True,
            "skipped": True,
            "copied": [],
            "conflicts": [],
            "source": None,
            "note": "Drive worklog 없음(클라우드·로컬만)",
        }
    copied: List[str] = []
    conflicts: List[str] = []
    try:
        os.makedirs(local_dir, exist_ok=True)
        names = set()
        try:
            names.update(n for n in os.listdir(local_dir) if _is_worklog_day_file(n))
        except OSError:
            pass
        try:
            names.update(n for n in os.listdir(drive_dir) if _is_worklog_day_file(n))
        except OSError:
            pass
        for name in sorted(names):
            loc = os.path.join(local_dir, name)
            drv = os.path.join(drive_dir, name)
            loc_ok = os.path.isfile(loc)
            drv_ok = os.path.isfile(drv)
            if loc_ok and not drv_ok:
                if _atomic_copy(loc, drv):
                    copied.append(f"→Drive:{name}")
                continue
            if drv_ok and not loc_ok:
                try:
                    from worklog_remote_sync import is_worklog_day_deleted

                    if is_worklog_day_deleted(name, local_dir):
                        try:
                            os.remove(drv)
                            copied.append(f"Drive삭제:{name}")
                        except OSError:
                            pass
                        # 월별 일지 시트도 Drive에 남아 있으면 제거
                        try:
                            iso = name.replace(".xlsx", "")
                            from datetime import date as _date

                            d_del = _date.fromisoformat(iso)
                            for dn in delete_worklog_day_from_drive(d_del, local_dir):
                                copied.append(f"Drive삭제:{dn}")
                        except Exception:
                            pass
                        continue
                except Exception:
                    pass
                if _atomic_copy(drv, loc):
                    copied.append(f"←Drive:{name}")
                continue
            if not (loc_ok and drv_ok):
                continue
            try:
                lm, dm = os.path.getmtime(loc), os.path.getmtime(drv)
                ls, ds = os.path.getsize(loc), os.path.getsize(drv)
            except OSError:
                continue
            if abs(lm - dm) < 1.0 and ls == ds:
                continue
            # 양쪽 모두 있고 내용/시간이 다르면 자동 덮어쓰지 않음 (충돌 안내)
            conflicts.append(name)
            continue
        loc_t = os.path.join(local_dir, "template.xlsx")
        drv_t = os.path.join(drive_dir, "template.xlsx")
        if os.path.isfile(loc_t) and not os.path.isfile(drv_t):
            if _atomic_copy(loc_t, drv_t):
                copied.append("→Drive:template.xlsx")
        elif os.path.isfile(drv_t) and not os.path.isfile(loc_t):
            if _atomic_copy(drv_t, loc_t):
                copied.append("←Drive:template.xlsx")
        _WL_SYNC_DONE = True
        return {
            "ok": True,
            "skipped": False,
            "copied": copied,
            "conflicts": conflicts,
            "source": drive_dir,
        }
    except Exception as e:
        _WL_SYNC_DONE = True
        return {
            "ok": False,
            "skipped": False,
            "copied": copied,
            "conflicts": conflicts,
            "source": drive_dir,
            "error": str(e),
        }


def push_worklog_day_to_drive(
    local_path: str,
    local_dir: str = "./uploaded_cache/worklog",
    *,
    force: bool = False,
) -> Optional[str]:
    """저장 직후 해당일 xlsx를 Drive worklog에 복사.

    force=False 이고 Drive 쪽이 더 최신이면 덮어쓰지 않고 None 반환
    (호출측에서 충돌 안내). force=True 이면 강제 복사.
    """
    drive_dir = resolve_drive_worklog_dir()
    if not drive_dir or not local_path or not os.path.isfile(local_path):
        return None
    name = os.path.basename(local_path)
    if not _is_worklog_day_file(name):
        return None
    dst = os.path.join(drive_dir, name)
    if (not force) and os.path.isfile(dst):
        try:
            lm, dm = os.path.getmtime(local_path), os.path.getmtime(dst)
            ls, ds = os.path.getsize(local_path), os.path.getsize(dst)
            if abs(lm - dm) >= 1.0 or ls != ds:
                # 기존 Drive 파일이 더 최신이면 충돌로 간주
                if dm > lm + 1.0:
                    return None
        except OSError:
            pass
    if _atomic_copy(local_path, dst):
        return dst
    return None


def push_worklog_month_archive_to_drive(
    local_month_path: str,
    *,
    year: Optional[int] = None,
    force: bool = False,
) -> Optional[str]:
    """월별 N월.xlsx 를 Drive worklog/일지/YYYY/ 로 복사 (로컬↔클라우드 공용)."""
    if not local_month_path or not os.path.isfile(local_month_path):
        return None
    name = os.path.basename(local_month_path)
    if not name.endswith("월.xlsx"):
        return None
    y = year
    if y is None:
        parent = os.path.basename(os.path.dirname(local_month_path))
        if parent.isdigit() and len(parent) == 4:
            y = int(parent)
    drv_dir = resolve_drive_worklog_archive_dir(y)
    if not drv_dir:
        return None
    dst = os.path.join(drv_dir, name)
    if (not force) and os.path.isfile(dst):
        try:
            lm, dm = os.path.getmtime(local_month_path), os.path.getmtime(dst)
            ls, ds = os.path.getsize(local_month_path), os.path.getsize(dst)
            if abs(lm - dm) >= 1.0 or ls != ds:
                if dm > lm + 1.0:
                    return None
        except OSError:
            pass
    if _atomic_copy(local_month_path, dst):
        return dst
    return None


def delete_worklog_day_from_drive(d: date, local_dir: str = "./uploaded_cache/worklog") -> list[str]:
    """Drive worklog 일자 xlsx + 월별 N월.xlsx 시트 삭제."""
    removed: List[str] = []
    drive_dir = resolve_drive_worklog_dir()
    if drive_dir:
        name = f"{d.isoformat()}.xlsx"
        path = os.path.join(drive_dir, name)
        if os.path.isfile(path):
            try:
                os.remove(path)
                removed.append(name)
            except OSError:
                pass
    try:
        from worklog_tab import delete_worklog_archive_sheet_at

        arch_dir = resolve_drive_worklog_archive_dir(d.year)
        if arch_dir:
            month_p = os.path.join(arch_dir, f"{d.month}월.xlsx")
            if os.path.isfile(month_p):
                got = delete_worklog_archive_sheet_at(month_p, d)
                if got:
                    removed.append(f"일지/{d.year}/{d.month}월.xlsx#{d.day}")
    except Exception:
        pass
    return removed


def resolve_drive_conflict(
    name: str,
    local_dir: str = "./uploaded_cache/worklog",
    *,
    prefer: str = "local",
) -> Optional[str]:
    """충돌 일자 파일을 prefer(local|drive) 쪽으로 맞춤. 성공 시 대상 경로."""
    if not _is_worklog_day_file(name):
        return None
    drive_dir = resolve_drive_worklog_dir()
    if not drive_dir:
        return None
    loc = os.path.join(local_dir, name)
    drv = os.path.join(drive_dir, name)
    if prefer == "drive":
        if os.path.isfile(drv) and _atomic_copy(drv, loc):
            return loc
        return None
    if os.path.isfile(loc) and _atomic_copy(loc, drv):
        return drv
    return None
