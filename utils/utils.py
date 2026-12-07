# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

# utils.py
import os
import sys
import hashlib
from typing import Optional

def get_port(env_name: str, default: int) -> int:
    """
    安全地从环境变量获取端口号
    """
    val = os.environ.get(env_name)
    if val is None:
        return default
    try:
        port = int(val)
        if not (1 <= port <= 65535):
            raise ValueError("端口超出有效范围 (1-65535)")
        return port
    except ValueError:
        print(f"环境变量 {env_name}={val} 无效，使用默认端口 {default}", file=sys.stderr)
        return default

def get_file_hash(file_path: str, algorithm='md5', chunk_size=8192) -> str:
    """计算文件哈希值（默认 MD5）"""
    hash_func = hashlib.new(algorithm)
    with open(file_path, 'rb') as f:
        while chunk := f.read(chunk_size):
            hash_func.update(chunk)
    return hash_func.hexdigest()

def _safe_unlink(path: Optional[str]):
    if not path:
        return
    try:
        if os.path.exists(path):
            os.unlink(path)
    except Exception:
        pass