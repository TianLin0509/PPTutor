"""用户最近真的打开过哪些稿子——直接读 PowerPoint 自己维护的「最近使用」列表。

搜一个常见词时同名、同题的稿子动辄几十份，光看文字分不出用户要哪份；他打开过的那份
可能性大得多。这份列表 PowerPoint 本来就记着（约 100 条，带时间），搜索时读一下注册表
就行：不埋点、不落盘、不外传，也不需要常驻。
"""
from __future__ import annotations

import logging
import os
import re
import threading
import time

log = logging.getLogger(__name__)

#: 打开得越近越可能再找它：每过这么多天，加分减半。
HALF_LIFE_DAYS = 30.0
_CACHE_SEC = 30.0
_ITEM_RE = re.compile(r"\[T([0-9A-Fa-f]{1,16})\][^*]*\*(.+)$")
_FILETIME_EPOCH = 11644473600.0

_lock = threading.Lock()
_cache: tuple[float, dict[str, float]] | None = None


def parse_item(value: str) -> tuple[str, float] | None:
    r"""``[F00000000][T01DC…][O00000000]*D:\方案.pptx`` → (路径, 打开时间)。云端地址不算。"""
    match = _ITEM_RE.search(value or "")
    if match is None or "://" in match.group(2):
        return None
    stamp = int(match.group(1), 16) / 1e7 - _FILETIME_EPOCH
    return (os.path.normcase(os.path.normpath(match.group(2))), stamp) if stamp > 0 else None


def _listed(read, handle, count: int) -> list:
    """逐项读；PowerPoint 正好在改列表、条目变少时，留下已经读到的。"""
    items = []
    for i in range(count):
        try:
            items.append(read(handle, i))
        except OSError:
            break
    return items


def _read_registry() -> dict[str, float]:
    if os.name != "nt":
        return {}
    import winreg

    def subkeys(key: str) -> list[str]:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as handle:
                return _listed(winreg.EnumKey, handle, winreg.QueryInfoKey(handle)[0])
        except OSError:
            return []

    found: dict[str, float] = {}
    office = r"Software\Microsoft\Office"
    for version in subkeys(office):
        if not version[:1].isdigit():
            continue
        base = rf"{office}\{version}\PowerPoint"
        lists = [rf"{base}\File MRU"]
        lists += [rf"{base}\User MRU\{user}\File MRU" for user in subkeys(rf"{base}\User MRU")]
        for key in lists:
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as handle:
                    values = _listed(winreg.EnumValue, handle, winreg.QueryInfoKey(handle)[1])
            except OSError:
                continue
            for name, value, _kind in values:
                item = parse_item(value) if name.startswith("Item") and isinstance(value, str) else None
                if item is not None and item[1] > found.get(item[0], 0.0):
                    found[item[0]] = item[1]
    return found


def recent() -> dict[str, float]:
    """{规范化路径: 最近打开时间}；读不到就是空，绝不影响搜索。"""
    global _cache
    now = time.monotonic()
    with _lock:
        if _cache is not None and now - _cache[0] < _CACHE_SEC:
            return _cache[1]
    try:
        found = _read_registry()
    except Exception:  # noqa: BLE001 只是排序参考
        log.debug("recent list unavailable", exc_info=True)
        found = {}
    with _lock:
        _cache = (now, found)
    return found


def strength(path: str, opened: dict[str, float], *, now: float | None = None) -> float:
    """0~1：刚打开过是 1，没打开过是 0。"""
    stamp = opened.get(os.path.normcase(os.path.normpath(path))) if opened else None
    if not stamp:
        return 0.0
    days = max(0.0, ((time.time() if now is None else now) - stamp) / 86400.0)
    return 0.5 ** (days / HALF_LIFE_DAYS)
