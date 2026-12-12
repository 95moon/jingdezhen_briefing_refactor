"""Small local-first cache for unchanged official platform Excel exports.

Reuses validated exports in order: manual files, long-term cache, historical archives, then download.
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Iterable


OFFICIAL_XLS_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")  # 旧版 .xls(BIFF8) 文件的固定魔数


class OfficialReportCacheError(RuntimeError):
    """Raised when a cached or manually supplied official export is invalid."""


# 含 OfficialReportCacheError / DailyChartError / WeeklyChartError（均继承 RuntimeError）
_CACHE_VALIDATION_ERRORS = (OSError, ValueError, RuntimeError)


def is_official_xls(path: Path) -> bool:
    try:
        return path.is_file() and path.read_bytes()[:8] == OFFICIAL_XLS_SIGNATURE
    except OSError:
        return False


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _new_index() -> dict[str, object]:
    return {"version": 1, "updated_at": None, "requests": {}, "change_history": []}


def load_report_cache_index(path: Path) -> dict[str, object]:
    if not path.is_file():
        return _new_index()
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("requests"), dict):
        raise OfficialReportCacheError(f"官方报表缓存索引格式不正确：{path}")
    payload.setdefault("change_history", [])
    return payload


def save_report_cache_index(path: Path, payload: dict[str, object]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    payload["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)


def report_request_key(category: str, query: dict[str, object]) -> str:
    serialized = json.dumps(query, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return f"{category}:{hashlib.sha256(serialized.encode('utf-8')).hexdigest()}"


def _validate_official_file(
    path: Path, validator: Callable[[Path], object]
) -> None:
    if not is_official_xls(path):
        raise OfficialReportCacheError(f"不是平台官方导出的BIFF8 Excel：{path}")
    result = validator(path)
    if result is False:
        raise OfficialReportCacheError(f"官方Excel内容校验未通过：{path}")


def register_official_report(
    *,
    index_path: Path,
    cache_root: Path,
    category: str,
    query: dict[str, object],
    source_path: Path,
    validator: Callable[[Path], object],
    origin: str,
) -> dict[str, object]:
    """Validate and register one untouched official XLS for an exact request."""
    source_path = source_path.resolve()
    _validate_official_file(source_path, validator)
    digest = file_sha256(source_path)
    category_dir = cache_root.resolve() / category
    category_dir.mkdir(parents=True, exist_ok=True)
    cached_path = category_dir / f"{digest[:16]}_{source_path.name}"
    if not cached_path.is_file():
        shutil.copy2(source_path, cached_path)

    index = load_report_cache_index(index_path)
    key = report_request_key(category, query)
    requests = index["requests"]
    previous = requests.get(key)
    registered_at = datetime.now(timezone.utc).astimezone().isoformat()
    entry = {
        "category": category,
        "query": query,
        "cached_file": str(cached_path.resolve()),
        "sha256": digest,
        "origin": origin,
        "source_file": str(source_path),
        "registered_at": registered_at,
    }
    if isinstance(previous, dict) and previous.get("sha256") != digest:
        index["change_history"].append(
            {
                "request_key": key,
                "category": category,
                "query": query,
                "changed_at": registered_at,
                "previous_sha256": previous.get("sha256"),
                "new_sha256": digest,
                "previous_cached_file": previous.get("cached_file"),
                "new_cached_file": str(cached_path.resolve()),
                "origin": origin,
            }
        )
    requests[key] = entry
    save_report_cache_index(index_path, index)
    return entry


def _cached_entry(
    *,
    index_path: Path,
    category: str,
    query: dict[str, object],
    validator: Callable[[Path], object],
) -> dict[str, object] | None:
    index = load_report_cache_index(index_path)
    entry = index["requests"].get(report_request_key(category, query))
    if not isinstance(entry, dict):
        return None
    cached_path = Path(str(entry.get("cached_file", "")))
    try:
        _validate_official_file(cached_path, validator)
    except _CACHE_VALIDATION_ERRORS:
        return None
    return entry


def get_cached_official_report(
    *,
    index_path: Path,
    category: str,
    query: dict[str, object],
    validator: Callable[[Path], object],
) -> tuple[Path, dict[str, object]]:
    """Read one exact validated cache entry without copying, scanning or downloading."""
    entry = _cached_entry(
        index_path=index_path,
        category=category,
        query=query,
        validator=validator,
    )
    if entry is None:
        raise OfficialReportCacheError(
            "本地官方报表缓存缺少或无法校验精确请求："
            f"{category}/{json.dumps(query, ensure_ascii=False, sort_keys=True)}"
        )
    cached_path = Path(str(entry["cached_file"])).resolve()
    return cached_path, {
        "status": "read_exact_long_term_cache_offline",
        "request_key": report_request_key(category, query),
        "cached_file": str(cached_path),
        "downloaded": False,
        "offline": True,
    }


def _historical_candidates(
    roots: Iterable[Path], filename: str, destination: Path
) -> list[Path]:
    candidates: list[Path] = []
    destination_resolved = destination.resolve()
    for root in roots:
        if not root.is_dir():
            continue
        for candidate in root.rglob(filename):
            try:
                if candidate.resolve() != destination_resolved and candidate.is_file():
                    candidates.append(candidate)
            except OSError:
                continue
    return sorted(
        candidates,
        key=lambda item: (item.stat().st_mtime_ns, str(item)),
        reverse=True,
    )


def acquire_official_report(
    *,
    index_path: Path,
    cache_root: Path,
    category: str,
    query: dict[str, object],
    destination: Path,
    validator: Callable[[Path], object],
    downloader: Callable[[Path], Path],
    manual_directory: Path | None = None,
    historical_roots: Iterable[Path] = (),
) -> tuple[Path, dict[str, object]]:
    """Use manual/cache/history first, otherwise download, while always archiving.

    Manually supplied files must keep the exact official filename expected for
    this request.  Their BIFF signature and contents are validated by the same
    parser used for automatic downloads.
    """
    destination.parent.mkdir(parents=True, exist_ok=True)

    if manual_directory is not None:
        manual_path = manual_directory / destination.name
        if manual_path.is_file():
            entry = register_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category=category,
                query=query,
                source_path=manual_path,
                validator=validator,
                origin="manual_official_export",
            )
            shutil.copy2(Path(str(entry["cached_file"])), destination)
            return destination, {
                "status": "reused_manual_official_export",
                "downloaded": False,
                "request_key": report_request_key(category, query),
                "cached_file": entry["cached_file"],
            }

    entry = _cached_entry(
        index_path=index_path,
        category=category,
        query=query,
        validator=validator,
    )
    if entry is not None:
        shutil.copy2(Path(str(entry["cached_file"])), destination)
        return destination, {
            "status": "reused_long_term_cache",
            "downloaded": False,
            "request_key": report_request_key(category, query),
            "cached_file": entry["cached_file"],
        }

    for candidate in _historical_candidates(
        historical_roots, destination.name, destination
    ):
        try:
            entry = register_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category=category,
                query=query,
                source_path=candidate,
                validator=validator,
                origin="existing_daily_archive",
            )
        except _CACHE_VALIDATION_ERRORS:
            continue
        shutil.copy2(Path(str(entry["cached_file"])), destination)
        return destination, {
            "status": "reused_existing_archive",
            "downloaded": False,
            "request_key": report_request_key(category, query),
            "cached_file": entry["cached_file"],
            "historical_source": str(candidate.resolve()),
        }

    downloaded_path = downloader(destination)
    if downloaded_path.resolve() != destination.resolve():
        shutil.copy2(downloaded_path, destination)
    entry = register_official_report(
        index_path=index_path,
        cache_root=cache_root,
        category=category,
        query=query,
        source_path=destination,
        validator=validator,
        origin="automatic_download",
    )
    return destination, {
        "status": "downloaded_and_cached",
        "downloaded": True,
        "request_key": report_request_key(category, query),
        "cached_file": entry["cached_file"],
    }
