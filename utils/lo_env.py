# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

"""跨平台 LibreOffice UNO 运行环境桥接。

职责：
1. 探测 LibreOffice 安装目录（Windows 注册表 / 常见路径 / 环境变量；Linux 常见路径）。
2. 把 UNO 运行时（uno.py、pyuno、URE bootstrap）注入当前 Python 进程。
3. 以「惰性代理」形式导出 `uno`、`PropertyValue`、`UnoSize`，
   使得各业务模块可以照常 `import uno` / `from com.sun.star.beans import PropertyValue`，
   而在 UNO 不可用时不会在 import 阶段直接崩溃（改为在使用时抛出中文提示）。

典型用法（Windows）：
    set LBP_LO_PROGRAM_DIR=C:\\Program Files\\LibreOffice\\program
    set LBP_LO_EXECUTABLE=C:\\Program Files\\LibreOffice\\program\\soffice.exe
    python main.py
"""

import os
import re
import sys
import glob
import shutil
import platform
import subprocess
from typing import Any

# ==================== 常量 ====================

# 环境变量名
ENV_PROGRAM_DIR = "LBP_LO_PROGRAM_DIR"      # LibreOffice program 目录
ENV_EXECUTABLE = "LBP_LO_EXECUTABLE"        # soffice 可执行文件
ENV_URE_BOOTSTRAP = "URE_BOOTSTRAP"         # UNO 运行时配置

_IS_WINDOWS = os.name == "nt"

# Windows 常见安装位置（按优先级）
_WINDOWS_PROGRAM_CANDIDATES = [
    r"C:\Program Files\LibreOffice\program",
    r"C:\Program Files (x86)\LibreOffice\program",
    r"C:\Program Files\LibreOffice 25\program",
    r"C:\Program Files\LibreOffice 24\program",
    r"C:\Program Files\LibreOffice 7\program",
    r"C:\Program Files\LibreOfficeDev 26\program",
]

# Linux 常见安装位置
_LINUX_PROGRAM_CANDIDATES = [
    "/opt/loongoffice/program",
    "/usr/lib/libreoffice/program",
    "/usr/lib64/libreoffice/program",
    "/opt/libreoffice/program",
    "/usr/bin",
]

# ==================== 状态 ====================

_state = {
    "program_dir": None,     # 探测到的 program 目录
    "executable": None,      # 探测到的 soffice 路径
    "prepared": False,       # 环境是否已注入
    "uno_module": None,      # 真实 uno 模块
    "uno_error": None,       # 导入失败原因
}


# ==================== 探测 ====================

def _looks_like_program_dir(path):
    """判断一个目录是否是**可用的** LibreOffice program 目录。
    """
    if not path or not os.path.isdir(path):
        return False

    has_soffice = any(
        os.path.exists(os.path.join(path, name))
        for name in ("soffice", "soffice.exe", "soffice.com")
    )
    has_uno = os.path.exists(os.path.join(path, "uno.py"))
    return has_soffice and has_uno


def _registry_office_dirs():
    """从 Windows 注册表读取 LibreOffice 安装目录。"""
    dirs = []
    try:
        import winreg
    except ImportError:
        return dirs

    def _read_key(hive, path, value_name):
        try:
            with winreg.OpenKey(hive, path) as key:
                value, _ = winreg.QueryValueEx(key, value_name)
                return value
        except OSError:
            return None

    # 1) LibreOffice 自定义的注册表项
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for path in (r"SOFTWARE\LibreOffice",
                     r"SOFTWARE\WOW6432Node\LibreOffice"):
            install_path = _read_key(hive, path, "InstallPath")
            if install_path:
                dirs.append(os.path.join(install_path, "program"))

    # 2) 卸载信息（DisplayName 含 LibreOffice）
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for path in (r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
                     r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"):
            try:
                with winreg.OpenKey(hive, path) as key:
                    count = winreg.QueryInfoKey(key)[0]
                    for i in range(count):
                        try:
                            sub_name = winreg.EnumKey(key, i)
                        except OSError:
                            continue
                        with winreg.OpenKey(key, sub_name) as sub:
                            try:
                                display = winreg.QueryValueEx(sub, "DisplayName")[0]
                            except OSError:
                                continue
                            if "libreoffice" not in str(display).lower():
                                continue
                            install_path = None
                            for name in ("InstallLocation", "InstallPath"):
                                try:
                                    install_path = winreg.QueryValueEx(sub, name)[0]
                                    break
                                except OSError:
                                    continue
                            if install_path:
                                dirs.append(os.path.join(install_path, "program"))
            except OSError:
                continue
    return dirs


def find_office_program_dir():
    """探测 LibreOffice 的 program 目录，找不到返回 None。"""
    if _state["program_dir"]:
        return _state["program_dir"]

    candidates = []

    # 1) 环境变量显式指定
    env_dir = os.environ.get(ENV_PROGRAM_DIR)
    if env_dir:
        candidates.append(env_dir)

    env_exe = os.environ.get(ENV_EXECUTABLE)
    if env_exe:
        candidates.append(os.path.dirname(os.path.abspath(env_exe)))

    # 2) 平台相关候选
    if _IS_WINDOWS:
        candidates.extend(_registry_office_dirs())
        candidates.extend(_WINDOWS_PROGRAM_CANDIDATES)
        candidates.extend(_LINUX_PROGRAM_CANDIDATES)  # WSL / 兼容环境
    else:
        candidates.extend(_LINUX_PROGRAM_CANDIDATES)
        candidates.extend(_WINDOWS_PROGRAM_CANDIDATES)

    for path in candidates:
        if _looks_like_program_dir(path):
            _state["program_dir"] = os.path.abspath(path)
            return _state["program_dir"]

    # 3) 兜底：全局搜索 soffice.exe（限制深度，避免全盘慢扫）
    if _IS_WINDOWS:
        roots = [os.environ.get("ProgramFiles", r"C:\Program Files"),
                 os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
                 os.environ.get("LOCALAPPDATA", "")]
        for root in roots:
            if not root or not os.path.isdir(root):
                continue
            for exe in glob.glob(os.path.join(root, "*", "program", "soffice.exe")):
                program_dir = os.path.dirname(exe)
                if _looks_like_program_dir(program_dir):
                    _state["program_dir"] = program_dir
                    return _state["program_dir"]
    return None


def find_soffice_executable():
    """探测 soffice 可执行文件路径，找不到返回 None。
    """
    if _state["executable"]:
        return _state["executable"]

    env_exe = os.environ.get(ENV_EXECUTABLE)
    if env_exe and os.path.exists(env_exe):
        _state["executable"] = os.path.abspath(env_exe)
        return _state["executable"]

    program_dir = find_office_program_dir()
    search_dirs = []
    if program_dir:
        search_dirs.append(program_dir)
    if _IS_WINDOWS:
        search_dirs.extend(_WINDOWS_PROGRAM_CANDIDATES)
    else:
        search_dirs.extend(_LINUX_PROGRAM_CANDIDATES)

    # Windows: soffice.com 优先
    names = ("soffice.com", "soffice.exe", "soffice") if _IS_WINDOWS else ("soffice", "soffice.com")
    for d in search_dirs:
        for name in names:
            candidate = os.path.join(d, name)
            if os.path.exists(candidate):
                _state["executable"] = candidate
                return candidate
    return None


def get_expected_python_version():
    """推断 pyuno 所需的 Python 版本。

    返回形如 (3, 11) 的元组；无法推断时返回 None。
    """
    program_dir = find_office_program_dir()
    if not program_dir:
        return None

    # 1) 优先：pyuno 实际链接的 python3XX.dll
    for entry in os.listdir(program_dir):
        m = re.match(r"^python(\d)(\d+)\.dll$", entry, re.IGNORECASE)
        if m:
            return (int(m.group(1)), int(m.group(2)))

    # 2) 兜底：python-core-3.x 目录名
    best = None
    for entry in os.listdir(program_dir):
        if entry.startswith("python-core-"):
            version = entry[len("python-core-"):]
            parts = version.split(".")
            if len(parts) >= 2 and parts[0].isdigit() and parts[1].isdigit():
                current = (int(parts[0]), int(parts[1]))
                if best is None or current > best:
                    best = current
    return best


# ==================== 环境注入 ====================

def prepare_uno_env():
    """把 UNO 运行时注入当前进程（幂等）。"""
    if _state["prepared"]:
        return _state["program_dir"]

    program_dir = find_office_program_dir()
    if not program_dir:
        _state["prepared"] = True
        return None

    # 1) sys.path：让 `import uno` 能找到 uno.py
    if program_dir not in sys.path:
        sys.path.insert(0, program_dir)

    # 2) PATH：让 pyuno / soffice 找到依赖的 DLL（Windows 必需）
    if _IS_WINDOWS:
        path_env = os.environ.get("PATH", "")
        parts = [p for p in path_env.split(os.pathsep) if p]
        if program_dir.lower() not in [p.lower() for p in parts]:
            os.environ["PATH"] = program_dir + os.pathsep + path_env
        # 预加载 DLL 目录（Python 3.8+）
        #
        # 注意：program 目录下带有 python3XX.dll（pyuno 的链接目标）。
        # 若当前 Python 的主次版本与它不一致，把该目录加入 DLL 搜索路径
        # 会让系统优先加载到不匹配的 python DLL，导致
        # "Module use of pythonXXX.dll conflicts with this version of Python"。
        # 因此这里只在版本匹配时才注入，版本不匹配时留待 _import_uno 报错。
        expected = get_expected_python_version()
        cur = (sys.version_info[0], sys.version_info[1])
        if expected is None or expected == cur:
            try:
                import ctypes  # noqa: F401
                os.add_dll_directory(program_dir)
            except (AttributeError, OSError):
                pass

    # 3) URE bootstrap：告诉 UNO 去哪找基础库
    if not os.environ.get(ENV_URE_BOOTSTRAP):
        for candidate in ("fundamentalrc", "fundamental.ini"):
            rc = os.path.join(program_dir, candidate)
            if os.path.exists(rc):
                os.environ[ENV_URE_BOOTSTRAP] = "file:///" + rc.replace("\\", "/").lstrip("/")
                break

    _state["program_dir"] = program_dir
    _state["prepared"] = True
    return program_dir


def _import_uno():
    """真正导入 uno 模块（带缓存）。"""
    if _state["uno_module"] is not None:
        return _state["uno_module"]
    if _state["uno_error"] is not None:
        raise RuntimeError(_state["uno_error"])

    prepare_uno_env()
    expected = get_expected_python_version()
    cur = (sys.version_info[0], sys.version_info[1])
    if expected and cur != expected:
        raise RuntimeError(_build_version_mismatch_message(expected, cur))

    try:
        import uno  # noqa: F401
        _state["uno_module"] = uno
        return uno
    except Exception as exc:  # ImportError / OSError( DLL 加载失败 ) 等
        hint = ""
        if expected and cur != expected:
            hint = _build_version_mismatch_message(expected, cur)
        _state["uno_error"] = (
            f"无法导入 LibreOffice UNO 运行时（uno）：{exc}\n"
            f"已探测到的 program 目录：{find_office_program_dir()}\n"
            f"请确认已安装 LibreOffice，并设置环境变量 {ENV_PROGRAM_DIR} / {ENV_EXECUTABLE}。{hint}"
        )
        raise RuntimeError(_state["uno_error"]) from exc


def _build_version_mismatch_message(expected, current):
    """构造 Python 版本不匹配的提示信息。"""
    return (
        f"\n当前 Python 为 {current[0]}.{current[1]}，"
        f"而该 LibreOffice 的 pyuno 需要 Python {expected[0]}.{expected[1]}。\n"
        f"原因：pyuno.pyd 链接到 program 目录下的 python{expected[0]}{expected[1]}.dll，"
        f"只能与同版本 Python 共存。\n"
        f"解决办法：改用 Python {expected[0]}.{expected[1]} 运行本程序"
        f"（版本号可从 program 目录下的 python{expected[0]}{expected[1]}.dll 文件名看出）。"
    )


def uno_available():
    """UNO 是否可用（不抛异常）。"""
    try:
        _import_uno()
        return True
    except Exception:
        return False


def get_uno_error():
    """返回 UNO 不可用的原因（可用时为 None）。"""
    if _state["uno_error"]:
        return _state["uno_error"]
    try:
        _import_uno()
    except Exception as exc:
        return str(exc)
    return None


# ==================== 惰性代理 ====================

class _UnoProxy:
    """uno 模块的惰性代理：属性访问时才真正触发 import。"""

    def __getattr__(self, item):
        return getattr(_import_uno(), item)

    def __dir__(self):
        try:
            return dir(_import_uno())
        except Exception:
            return []


class _StructFactory:
    """com.sun.star.* 结构体的兼容工厂。
    """

    def __init__(self, struct_name):
        self._struct_name = struct_name

    def _create(self):
        uno = _import_uno()
        return uno.createUnoStruct(self._struct_name)

    def __call__(self, *args, **kwargs):
        obj = self._create()
        if len(args) == 2:
            obj.Width = int(args[0])
            obj.Height = int(args[1])
        elif len(args) == 1:
            raise TypeError(
                f"{self._struct_name} 工厂只接受 0 或 2 个位置参数"
            )
        for key, value in kwargs.items():
            setattr(obj, key, value)
        return obj

    def __getattr__(self, item):
        return getattr(self._create(), item)


#: 惰性代理对象，替代 `import uno`
uno = _UnoProxy()

#: 替代 `from com.sun.star.beans import PropertyValue`
PropertyValue = _StructFactory("com.sun.star.beans.PropertyValue")

#: `PropertyValue` 的别名（与工程内既有的 `UnoProp` 命名保持一致）
UnoProp = PropertyValue

#: 替代 `from com.sun.star.awt import Size`
UnoSize = _StructFactory("com.sun.star.awt.Size")


def uno_filter_data(props) -> Any:
    """把 PropertyValue 序列包装成过滤器要求的类型。

    Args:
        props: PropertyValue 序列（可直接传 list/tuple）

    Returns:
        可直接赋给 ``PropertyValue.Value`` 的 uno.Any
    """
    uno = _import_uno()
    return uno.Any("[]com.sun.star.beans.PropertyValue", tuple(props))


def get_runtime_info():
    """返回运行时信息（用于日志/诊断）。"""
    return {
        "platform": platform.system(),
        "python": f"{sys.version_info[0]}.{sys.version_info[1]}.{sys.version_info[2]}",
        "program_dir": find_office_program_dir(),
        "executable": find_soffice_executable(),
        "expected_python": get_expected_python_version(),
        "python_matches": python_version_matches(),
        "uno_available": uno_available(),
        "uno_error": get_uno_error(),
    }


def python_version_matches():
    """当前 Python 的主次版本是否与 pyuno 要求的版本一致。"""
    expected = get_expected_python_version()
    if expected is None:
        return None  # 无法判断
    return (sys.version_info[0], sys.version_info[1]) == expected


def find_matching_python(project_root=None):
    """寻找与 pyuno ABI 匹配的可执行 Python。

    Returns:
        (exe_path, args_prefix) 或 (None, None)
    """
    expected = get_expected_python_version()
    if expected is None:
        return None, None

    tag = f"{expected[0]}{expected[1]}"
    root = project_root or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

    # 1) 项目内便携版
    portable = os.path.join(root, f"py{tag}", "python.exe")
    if os.path.exists(portable):
        return portable, ""

    # 2) 项目内 venv
    venv_py = os.path.join(root, "venv", "Scripts", "python.exe")
    if os.path.exists(venv_py):
        try:
            out = subprocess.run(
                [venv_py, "-c", "import sys;print('%d.%d' % sys.version_info[:2])"],
                capture_output=True, text=True, timeout=20,
            )
            if out.stdout.strip() == f"{expected[0]}.{expected[1]}":
                return venv_py, ""
        except Exception:
            pass

    # 3) 系统 Python
    candidates = []
    for exe in ("python.exe", "python3.exe"):
        found = shutil.which(exe)
        if found:
            candidates.append(found)
    for ver in range(expected[1], 6, -1):
        for exe in (f"py.exe",):
            found = shutil.which(exe)
            if found:
                candidates.append((found, [f"-{expected[0]}.{ver}"]))

    for item in candidates:
        exe, prefix = (item, []) if isinstance(item, str) else item
        try:
            out = subprocess.run(
                [exe] + prefix + ["-c", "import sys;print('%d.%d' % sys.version_info[:2])"],
                capture_output=True, text=True, timeout=20,
            )
            if out.stdout.strip() == f"{expected[0]}.{expected[1]}":
                return exe, prefix
        except Exception:
            continue

    return None, None
