import os
import json
import threading
import time
import logging
from pathlib import Path
from collections import OrderedDict
from utils.utils import get_file_hash
from config.settings import UNO_CONST
from dataclasses import dataclass
from typing import Optional

logger = logging.getLogger("FileCache")

# ==================== 通用 payload 缓存（文件/doc + 失效 + 释放） ====================
class _PayloadCache:
    """通用 payload 缓存：dict[file_path, (payload, mtime, weight)] + LRU + 存活校验 + 释放回调。

    - PDF 缓存：payload 为磁盘路径（str），不传 weight，退化为纯 LRU。
    - doc 缓存：payload 为 UNO doc 对象，传入 load_cost 作为权重，优先淘汰权重小的。
    """

    def __init__(self, max_size: int, is_alive, dispose, name: str = ""):
        self._cache: "OrderedDict[str, tuple]" = OrderedDict()
        self._lock = threading.Lock()
        self._max = max_size
        self._is_alive = is_alive
        self._dispose = dispose
        self._name = name
        self._pinned: set = set()
        self._deferred: dict = {}

    def pin(self, file_path: str):
        with self._lock:
            self._pinned.add(file_path)

    def unpin(self, file_path: str):
        with self._lock:
            self._pinned.discard(file_path)
            payload = self._deferred.pop(file_path, None)
            self._enforce_capacity_locked(protect=file_path)
        if payload is not None:
            try:
                self._dispose(payload)
            except Exception:
                pass

    def get(self, file_path: str):
        with self._lock:
            entry = self._cache.get(file_path)
            if entry is None:
                return None
            payload, cached_mtime = entry[0], entry[1]
            if self.get_mtime(file_path) != cached_mtime:
                logger.debug(f"源文件已变更，{self._name} 缓存失效: {os.path.basename(file_path)}")
                self._remove_locked(file_path, payload)
                return None

            if not self._is_alive(payload):
                logger.debug(f"{self._name} 缓存已失效: {os.path.basename(file_path)}")
                self._remove_locked(file_path, payload)
                return None
            # 真 LRU：命中即提升为新近使用
            self._cache.move_to_end(file_path)
            logger.debug(f"{self._name} 缓存命中: {os.path.basename(file_path)}")
            return payload

    def put(self, file_path: str, payload, weight: float = 0.0) -> bool:
        """写入缓存，返回是否成功写入。
        :param weight: 缓存权重（如加载耗时），默认 0.0 即退化为纯 LRU。
        """
        if payload is None:
            return False
        with self._lock:
            old = self._cache.get(file_path)
            if old is not None and old[0] is not payload:
                self._remove_locked(file_path, old[0])
            
            # 插入前腾位置，判断权重是否足够
            if not self._make_room_locked(incoming=file_path, incoming_weight=weight):
                return False
                
            self._cache[file_path] = (payload, self.get_mtime(file_path), weight)
            self._cache.move_to_end(file_path)
            logger.debug(f"{self._name} 已缓存: {os.path.basename(file_path)} (权重: {weight:.2f})")
            return True

    def update_weight(self, file_path: str, delta: float):
        """追加权重（比如数页耗时也应该算作缓存的收益）。"""
        if delta <= 0:
            return
        with self._lock:
            entry = self._cache.get(file_path)
            if entry is not None:
                payload, mtime, old_weight = entry
                self._cache[file_path] = (payload, mtime, old_weight + delta)
                self._cache.move_to_end(file_path)

    def _make_room_locked(self, incoming=None, incoming_weight: float = 0.0) -> bool:
        """插入前腾位置：若缓存已满，找出权重最低的候选。
        如果新来的权重 <= 最弱候选的权重，则拒绝写入。
        """
        while len(self._cache) >= self._max:
            victim = self._pick_victim_locked(skip=incoming)
            if victim is None:
                # 全被 pin，无法淘汰，允许临时超额
                return True
            
            victim_entry = self._cache[victim]
            victim_weight = victim_entry[2] if len(victim_entry) > 2 else 0.0
            
            # 权重拦截：如果新来的不如当前最弱的，就不配占坑
            if incoming_weight > 0 and incoming_weight <= victim_weight:
                return False
                
            self._remove_locked(victim, self._cache[victim][0])
        return True

    def _enforce_capacity_locked(self, protect=None):
        while len(self._cache) > self._max:
            victim = self._pick_victim_locked(skip=protect)
            if victim is None:
                break
            self._remove_locked(victim, self._cache[victim][0])

    def _pick_victim_locked(self, skip=None):
        """挑一个可淘汰的 key：优先找权重最小的，权重相同则按 LRU（先遍历到的）淘汰。"""
        victim = None
        min_weight = float('inf')
        for key in self._cache:
            if key in self._pinned or key == skip:
                continue
            entry = self._cache[key]
            weight = entry[2] if len(entry) > 2 else 0.0
            if weight < min_weight:
                min_weight = weight
                victim = key
        return victim

    def remove(self, file_path: str):
        self.forget(file_path)

    def forget(self, file_path: str):
        with self._lock:
            entry = self._cache.pop(file_path, None)
            deferred = self._deferred.pop(file_path, None)
            self._pinned.discard(file_path)
        payloads = []
        if entry is not None:
            payloads.append(entry[0])
        if deferred is not None and not any(deferred is p for p in payloads):
            payloads.append(deferred)
        for payload in payloads:
            self._dispose_payload(payload)

    def clear(self):
        with self._lock:
            for file_path in list(self._cache.keys()):
                self._remove_locked(file_path, self._cache[file_path][0])
            deferred, self._deferred = self._deferred, {}
            self._pinned.clear()
        for payload in deferred.values():
            self._dispose_payload(payload)

    def _remove_locked(self, file_path: str, payload):
        self._cache.pop(file_path, None)
        if payload is None:
            return
        if file_path in self._pinned:
            self._deferred[file_path] = payload
            return
        self._dispose_payload(payload)

    def _dispose_payload(self, payload):
        try:
            self._dispose(payload)
        except Exception:
            pass

    def get_mtime(self, file_path: str):
        try:
            return os.path.getmtime(file_path)
        except OSError:
            return 0

# ==================== 通用 LRU（K-V，无失效/释放） ====================
class LRUCache:
    """纯 K-V LRU，容量满时淘汰最久未访问的项。
    线程安全由调用方保证（UI 线程独占即可）。"""
    def __init__(self, capacity: int):
        self._cap = capacity
        self._d: "OrderedDict" = OrderedDict()

    def get(self, key):
        if key in self._d:
            self._d.move_to_end(key)
            return self._d[key]
        return None

    def put(self, key, value):
        self._d[key] = value
        self._d.move_to_end(key)
        while len(self._d) > self._cap:
            self._d.popitem(last=False)

    def has(self, key) -> bool:
        return key in self._d

    def clear(self):
        self._d.clear()

@dataclass
class PPTMetadata:
    notes: list
    outline: str

class PPTMetadataCache:
    """PPT 备注/大纲的磁盘 JSON 缓存，按源文件 mtime + schema 版本失效。"""
    SCHEMA_VERSION = 1

    def __init__(self, cache_dir: str):
        self._dir = Path(cache_dir)
        self._dir.mkdir(parents=True, exist_ok=True)

    def read(self, file_path: str) -> Optional[PPTMetadata]:
        path = self._cache_path(file_path)
        if not path.is_file():
            return None
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            return None
        if data.get("version") != self.SCHEMA_VERSION:
            return None
        if data.get("mtime") != self._safe_mtime(file_path):
            return None
        notes = data.get("notes")
        if notes and not all(isinstance(n, dict) and "paras" in n for n in notes):
            return None
        return PPTMetadata(notes=notes or [], outline=data.get("outline", ""))

    def write(self, file_path: str, notes: list, outline: str):
        data = {
            "version": self.SCHEMA_VERSION,
            "mtime": self._safe_mtime(file_path),
            "notes": notes,
            "outline": outline,
        }
        path = self._cache_path(file_path)
        tmp = path.with_suffix(path.suffix + ".tmp")
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            os.replace(tmp, path)
        except Exception:
            if tmp.exists():
                try: tmp.unlink()
                except Exception: pass
            raise

    def invalidate(self, file_path: str):
        path = self._cache_path(file_path)
        try:
            if path.is_file():
                path.unlink()
        except Exception:
            pass

    def _cache_path(self, file_path: str) -> Path:
        return self._dir / f"{get_file_hash(file_path)}.meta.json"

    @staticmethod
    def _safe_mtime(file_path: str) -> float:
        try:
            return os.path.getmtime(file_path)
        except OSError:
            return 0

# ==================== 模块级单例 ====================
ppt_metadata_cache = PPTMetadataCache(UNO_CONST["META_CACHE_DIR"])