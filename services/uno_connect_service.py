# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

import tempfile
import subprocess
import time
import fitz
import os
import threading
import socket
import json
import shutil
from utils.lo_env import uno, UnoProp

from PySide6.QtCore import QObject, Signal, QMutex
from config.settings import DEFAULT_PRINTER_ID, UNO_CONST, SUPPORTED_EXTENSIONS
from models.file_model import (
    PaperOrientations, DuplexMode, ScalingMode, LayoutMode,
    PrintParams,
)
from utils.paper_utils import PaperSizeHelper,DocumentHelper
from services.create_nup_pdf import create_nup_pdf, create_booklet_pdf
from services.excel_layout_engine import ExcelLayoutEngine
from services.ppt_layout_engine import PPTLayoutEngine
from services.stats_service import StatsService
from log.logger import get_logger
from services.print_job_monitor import PrintStatus
from services.print_job_monitor import PrintJobMonitor
from utils.cache_utils import _PayloadCache, ppt_metadata_cache
from services.pdf_rasterizer import PdfRasterizer


logger = get_logger("UnoConnectorService")


class UnoConnectorService(QObject):
    # 信号定义,接收外部文件列表信号
    files_received = Signal(list)
    DOC_CACHE_MIN_LOAD_TIME = 1.0 
    def __init__(self):
        super().__init__()
        self.local_ctx = None
        self.desktop = None
        self.process = None
        self.is_temp_instance = False
        self.temp_profile_dir = None
        
        # 互斥锁：确保 UNO 操作串行化
        self.uno_lock = QMutex()
        self.ipc_socket = None
        self.is_ipc_server = False
        self._ipc_thread = None
        self._printer_cache = []
        self._cache_time = 0

        # 缓存原始文件转换后的 raw PDF，供页码获取/预览/打印复用。
        self._pdf_cache = _PayloadCache(
            max_size=50,
            is_alive=lambda p: bool(p) and os.path.exists(p),
            dispose=self._dispose_pdf_file,
            name="PDF",
        )

        # doc 缓存（Excel 专用，max=8）
        self._doc_cache = _PayloadCache(
            max_size=8,
            is_alive=self._is_doc_alive,
            dispose=self._dispose_doc,
            name="doc",
        )

        # UNO 忙时无法立刻释放的 forget 请求，等下次持锁时补做
        self._pending_forget: set = set()

        self._pdf_rasterizer = PdfRasterizer(logger_=logger)

    # ================= 1. 核心连接与启动逻辑 =================
    def connect_or_start(self, timeout=10):
        """连接现有 LO 或启动新的 Headless 实例"""
        if self.desktop:
            return True
        if self._connect_to_existing():
            self.is_temp_instance = False
            logger.info("成功连接到现有的 Office 实例")
            return True

        # 2. 启动新实例
        logger.info("未检测到运行中的服务，正在启动 Headless 实例...")
        if self.start_headless_instance():
            for _ in range(timeout * 2): # 增加等待次数
                time.sleep(0.5)
                if self._connect_to_existing():
                    self.is_temp_instance = True
                    logger.info("后台 Headless 服务启动成功")
                    return True
        logger.error("无法启动或连接 Office 服务")
        return False

    def _connect_to_existing(self):
        try:
            local_ctx = uno.getComponentContext()
            resolver = local_ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local_ctx)
            ctx = resolver.resolve(f"uno:socket,host={UNO_CONST["HOST"]},port={UNO_CONST["UNO_PORT"]};urp;StarOffice.ComponentContext")
            self.desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            self.local_ctx = ctx
            logger.debug(f"UNO 连接成功: {UNO_CONST['HOST']}:{UNO_CONST['UNO_PORT']}")
            return True
        except Exception as e:
            logger.debug(f"连接现有实例失败: {e}")
            return False

    def start_headless_instance(self):
        """启动带临时配置的 Headless 实例"""
        try:
            # 创建唯一的临时配置目录
            self.temp_profile_dir = tempfile.mkdtemp(prefix="lo_batch_")

            cmd = [UNO_CONST['LO_EXECUTABLE'],"--headless","--invisible","--norestore",
                "--nologo","--nodefault","--nolockcheck",
                f"--accept=socket,host={UNO_CONST['HOST']},port={UNO_CONST['UNO_PORT']};urp;",
                f"-env:UserInstallation=file://{self.temp_profile_dir}"  # 隔离配置
            ]
            
            logger.info(f"启动命令: {' '.join(cmd)}")
            env = os.environ.copy()
            self.process = subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,env=env)
            logger.debug("LO 进程已启动 (PID: %s)", self.process.pid)
            return True
        except Exception as e:
            logger.error(f"启动 LO 实例失败: {e}", exc_info=True)
            if self.temp_profile_dir and os.path.exists(self.temp_profile_dir):
                shutil.rmtree(self.temp_profile_dir, ignore_errors=True)
            return False

    # ================= 2. 单例 IPC 通信逻辑 =================
    def start_ipc_server(self):
        """启动 IPC 监听服务器"""
        if self.is_ipc_server:  return True
        self.ipc_socket = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self.ipc_socket.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            self.ipc_socket.bind((UNO_CONST['HOST'], UNO_CONST['IPC_PORT']))
            self.ipc_socket.listen(5)
            self.is_ipc_server = True
            logger.info(f"📡 IPC 服务已启动 (端口 {UNO_CONST['IPC_PORT']})")
            
            # 启动监听线程
            self._ipc_thread = threading.Thread(target=self._ipc_loop, daemon=True)
            self._ipc_thread.start()
            return True
        except OSError as e:
            logger.error(f"IPC 启动失败: {e}")
            return False

    def send_files_to_instance(self, files):
        """向运行中的实例发送文件。如果发送成功返回 True，否则返回 False。"""
        try:
            with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
                s.settimeout(1.0)
                s.connect((UNO_CONST['HOST'], UNO_CONST['IPC_PORT']))
                payload = json.dumps({"files": [os.path.abspath(f) for f in files]}).encode('utf-8')
                s.sendall(len(payload).to_bytes(4, 'big') + payload)
                return True
        except (ConnectionRefusedError, socket.timeout, OSError):
            return False

    def _ipc_loop(self):
        """IPC 监听循环"""
        while self.is_ipc_server:
            try:
                conn, addr = self.ipc_socket.accept()
                threading.Thread(target=self._handle_ipc_client, args=(conn,), daemon=True).start()
            except Exception as e:
                if self.is_ipc_server:
                    logger.error(f"IPC 接受连接错误: {e}")
                break

    def _handle_ipc_client(self, conn):
        """处理单个 IPC 客户端连接"""
        try:
            raw_len = conn.recv(4)
            if not raw_len: return
            length = int.from_bytes(raw_len, 'big')
            data = b""
            while len(data) < length:
                chunk = conn.recv(length - len(data))
                if not chunk:
                    break
                data += chunk
            
            payload = json.loads(data.decode('utf-8'))
            files = payload.get("files", [])
            if files:
                logger.info(f"📩 收到外部文件请求: {len(files)} 个文件")
                self.files_received.emit(files)
        except Exception as e:
            logger.error(f"IPC 数据处理错误: {e}")
            import traceback
            traceback.print_exc()
        finally:
            conn.close()

    # ================= 3. 业务逻辑 (页码/打印) =================

    def print_document(self, file_path, params: PrintParams):
        """
        打印流程
        """
        logger.info(f"开始打印任务: {os.path.basename(file_path)}")
        temp_files = []
        target_doc = None
        self.uno_lock.lock()
        try:
            if not self.desktop and not self.connect_or_start():
                return False, "打印引擎未就绪"

            ext = os.path.splitext(file_path)[1].lower()

            # 生成待打印 PDF
            source_pdf = None
            processed_pdf = None
            already_laid_out = False

            if ext in SUPPORTED_EXTENSIONS.get("PPT", []):
                # PPT：布局引擎内部走 PDF 缓存，原始 PPT 不经 UNO 加载
                processed_pdf = PPTLayoutEngine(self).generate_layout_pdf(file_path, params)
                already_laid_out = True

            elif ext in SUPPORTED_EXTENSIONS.get("Excel", []):
                # Excel：引擎内部从 PrintParams 派生 Calc 选项与方向
                source_pdf = ExcelLayoutEngine(self).generate_layout_pdf(file_path, params)

            elif ext == ".pdf":
                source_pdf = file_path
            else:
                source_pdf = self.get_or_create_pdf(file_path)
                if not source_pdf:
                    return False, "文档转换失败"
            
            if not already_laid_out:
                cached_pdf = self.get_cached_pdf(file_path)
                if source_pdf != file_path and source_pdf != cached_pdf:
                    temp_files.append(source_pdf)

                processed_pdf = self._process_flat_pdf_for_print(
                    source_pdf, params, temp_files)

            if not processed_pdf or not os.path.exists(processed_pdf):
                return False, "文档处理失败"
            # 缓存的 raw PDF 与原始文件不能被当作临时文件清理
            if processed_pdf != self.get_cached_pdf(file_path) and processed_pdf != file_path:
                temp_files.append(processed_pdf)

            uno_pdf = self._pdf_rasterizer.rasterize_if_needed(processed_pdf)
            if uno_pdf != processed_pdf:
                temp_files.append(uno_pdf)

            # UNO 加载（处理后的 PDF）
            target_doc = self._load_document_safely(uno_pdf, cache=False)
            if not target_doc:
                return False, "打印文档加载失败"

            # 设置打印机属性
            print_props = self.build_printer_properties(params)
            try:
                target_doc.setPrinter(tuple(print_props))
            except Exception:
                pass
            
            # 执行打印
            print_opts = self.build_print_options(params,file_path)

            monitor = PrintJobMonitor(file_path)
            listener = monitor.create_listener()

            try:
                XPrintJobBroadcaster = uno.getTypeByName("com.sun.star.view.XPrintJobBroadcaster")
                broadcaster = target_doc.queryInterface(XPrintJobBroadcaster)
                if broadcaster is not None:
                    broadcaster.addPrintJobListener(listener)
                    logger.info(f"✅ 已注册打印监听器: {os.path.basename(file_path)}")
                else:
                    logger.warning("⚠️ 无法获取 XPrintJobBroadcaster")
            except Exception as e:
                logger.error(f"❌ 注册监听器失败: {e}")

            # 执行打印
            target_doc.print(print_opts)
            logger.info(f"📤 打印命令已发送: {os.path.basename(file_path)}")

            # 等待结果
            result = monitor.wait_for_result(timeout=60)

            if result["status"] == PrintStatus.SUBMITTED:
                return True, result["message"]
            else:
                return False, result["message"]

        except Exception as e:
            logger.error(f"打印异常: {e}", exc_info=True)
            return False, str(e)
        finally:
            self.uno_lock.unlock()
            self._dispose_doc(target_doc)
            self._cleanup_resources(None, temp_files)

    def _process_flat_pdf_for_print(self, pdf_to_process, params: PrintParams,
                                    temp_files):
        """
        对平面 PDF（原生 PDF 或 Word/图片转换结果）做布局处理：
        缩放/旋转/居中/N-up/小册子。纯 fitz 操作，不涉及 UNO。

        纸张尺寸与方向统一从 :class:`PrintParams` 派生，避免调用方重复计算。
        """
        user_landscape = (params.orientation == PaperOrientations.LANDSCAPE)
        paper_info = PaperSizeHelper.get_raw_data_by_display_name(params.paper_size)
        target_w_mm = float(paper_info['width'])
        target_h_mm = float(paper_info['height'])

        processed_pdf = None
        if params.layout_mode == LayoutMode.PAGE_SCALE:
            need_scale = (params.scaling_mode == ScalingMode.FIT_TO_PRINTABLE)
            if need_scale:
                processed_pdf = self.scale_pdf_vector(pdf_to_process, target_w_mm, target_h_mm, user_landscape)
            else:
                # 非缩放模式：根据方向选择旋转或居中
                if user_landscape:
                    processed_pdf = self.rotate_pdf_only(pdf_to_process, target_w_mm, target_h_mm)
                else:
                    processed_pdf = self.center_pdf_only(pdf_to_process, target_w_mm, target_h_mm)
        elif params.layout_mode == LayoutMode.N_UP:
            pre_process_pdf = self._create_pdf_subset(pdf_to_process, params.page_range)
            # 如果用户选择了横向，交换纸张尺寸
            if user_landscape:
                paper_width, paper_height = target_h_mm, target_w_mm
            else:
                paper_width, paper_height = target_w_mm, target_h_mm
            processed_pdf = create_nup_pdf(pre_process_pdf, rows=params.n_up_layout.rows, cols=params.n_up_layout.cols,
                layout_order=params.n_up_layout.direction, paper_size=(paper_width, paper_height), orientation=params.orientation,
                draw_borders=params.n_up_layout.draw_border
            )
            if pre_process_pdf != pdf_to_process:
                temp_files.append(pre_process_pdf)

        elif params.layout_mode == LayoutMode.BOOKLET:
            pre_process_pdf = self._create_pdf_subset(pdf_to_process, params.page_range)
            paper_width = max(target_w_mm, target_h_mm)
            paper_height = min(target_w_mm, target_h_mm)
            processed_pdf = create_booklet_pdf(pre_process_pdf, paper_size=(paper_width, paper_height), direction=params.booklet.direction)
            if pre_process_pdf != pdf_to_process:
                temp_files.append(pre_process_pdf)

        return processed_pdf

    def _cleanup_resources(self, docs=None, paths=None):
        """统一资源清理"""
        if docs:
            for d in docs:
                try: d.close(True)
                except: pass
        if paths:
            for path in paths:
                if path is None:continue
                for i in range(5): # 最多重试5次
                    try:
                        os.unlink(path)
                        logger.debug(f"成功清理临时文件: {path}")
                        break
                    except PermissionError:
                        time.sleep(0.5)
                    except Exception as e:
                        logger.error(f"清理临时文件失败: {path}, 错误: {e}")
                        break

    def _load_document_safely(self, file_path: str, cache: bool = False):
        """加载文档。

        Args:
            file_path: 文件路径
            cache: 是否放入 doc 缓存。默认 False（推荐）——"用完即关"，
                   调用方负责在使用后调用 _dispose_doc(doc) 关闭。
                   只有需要反复访问 doc 的场景（如备注/大纲提取）才传 True，
                   缓存容量极小且有内存水位保护。
        Returns:
            UNO 文档对象，失败返回 None
        """
        try:
            url = uno.systemPathToFileUrl(file_path)
            load_props = self.get_readonly_property()
            doc = self.desktop.loadComponentFromURL(url, "_blank", 0, tuple(load_props))
            if cache and doc is not None:
                self._doc_cache.put(file_path,doc)
            return doc
        except Exception as e:
            logger.error(f"加载失败: {e}")
            return None

    # ================= Doc/PDF 缓存管理 =================

    @staticmethod
    def _is_doc_alive(doc) -> bool:
        """探测 UNO doc 是否仍可用；UNO 无 isDisposed，用轻量属性试探。"""
        try:
            doc.getPropertyValue("IsModified")
            return True
        except Exception:
            return False

    def get_cached_doc(self,file_path: str):
        return self._doc_cache.get(file_path)

    def remove_cached_doc(self,file_path: str):
        return self._doc_cache.remove(file_path)

    def get_cached_pdf(self,file_path: str):
        return self._pdf_cache.get(file_path)

    def remove_cached_pdf(self,file_path: str):
        return self._pdf_cache.remove(file_path)

    def forget(self, file_path: str):
        """彻底忘记一个文件：doc / PDF 缓存、暂缓队列、打印设置指纹。
        文件从列表里删除时**必须**调用，否则这个 doc 会一直常驻到进程退出
        """
        # 只等 300ms：forget() 由 UI 线程调用，长时间阻塞会卡界面。
        # 拿不到锁就记账，等下次持锁时补做（_flush_pending_forget）。
        if self.uno_lock.tryLock(300):
            try:
                self._forget_locked(file_path)
            finally:
                self.uno_lock.unlock()
            return
        # UNO 正忙：先记账，等下次拿到锁再释放，避免跨线程 close 文档
        logger.warning(
            f"UNO 忙，延后释放缓存: {os.path.basename(file_path)}"
        )
        self._pending_forget.add(file_path)

    def _forget_locked(self, file_path: str):
        """【必须持有 self.uno_lock】"""
        doc = None
        try:
            doc = self.get_cached_doc(file_path)
        except Exception:
            doc = None
        if doc is not None:
            try:
                ExcelLayoutEngine.forget_settings(doc)
            except Exception:
                pass
        self._doc_cache.forget(file_path)
        self._pdf_cache.forget(file_path)

    def _flush_pending_forget(self):
        """【必须持有 self.uno_lock】补做之前没拿到锁的 forget。"""
        if not self._pending_forget:
            return
        for path in list(self._pending_forget):
            self._pending_forget.discard(path)
            try:
                self._forget_locked(path)
            except Exception:
                pass

    def load_doc_for_cache(self, file_path: str) -> bool:
        """加载 Excel doc 并写入单槽缓存。
        """
        self._flush_pending_forget()
        if self._doc_cache.get(file_path):
            return True
        t0 = time.perf_counter()
        doc = self._load_document_safely(file_path, cache=False)
        load_cost = time.perf_counter() - t0
        if not doc: return False

        keep = (
            load_cost >= self.DOC_CACHE_MIN_LOAD_TIME
            and doc.supportsService("com.sun.star.sheet.SpreadsheetDocument")
            and self._doc_cache.put(file_path, doc, weight=load_cost)
        )
        if not keep:
            self._dispose_doc(doc)
        return keep

    def pin_doc(self, file_path: str):
        """把缓存里的 doc 标记为「正在使用」，禁止 LRU 淘汰它。
        """
        self._doc_cache.pin(file_path)

    def unpin_doc(self, file_path: str):
        """解除固定；若该 doc 此前被淘汰但暂缓释放，此时真正关闭。"""
        self._doc_cache.unpin(file_path)

    @staticmethod
    def _dispose_pdf_file(pdf_path: str):
        if pdf_path and os.path.exists(pdf_path):
            os.unlink(pdf_path)

    @staticmethod
    def _dispose_doc(doc):
        if doc is not None:
            doc.close(True)

    # ================= PDF 转换 & 通用方法 =================

    def get_or_create_pdf(self, file_path: str) -> str:
        """
        获取文件的 raw PDF 路径（复用缓存，避免重复转换）。
        - PDF 文件直接返回原路径；
        - 其他文件先查 PDF 缓存，未命中则【用完即关】地加载 doc、
          转换为 PDF、写入缓存，然后立即关闭 doc 释放 LO 内存。
        """
        # PDF 文件本身不需要转换
        if file_path.lower().endswith('.pdf'):
            return file_path

        # 查缓存
        cached = self._pdf_cache.get(file_path)
        if cached:
            return cached

        # 未命中：加载 doc（不缓存，用完即关）→ 转换 → 缓存 → 立即关闭
        doc = self._load_document_safely(file_path, cache=False)
        if not doc:
            logger.error(f"无法加载文档以生成 PDF: {file_path}")
            return None

        try:
            pdf_path = self.export_doc_to_pdf(doc)
            if pdf_path:
                self._pdf_cache.put(file_path, pdf_path)
            # 如果是 PPT，提取元数据并缓存
            ext = os.path.splitext(file_path)[1].lower()
            if ext in SUPPORTED_EXTENSIONS.get("PPT"):
                try:
                    notes = PPTLayoutEngine(self)._extract_notes_paras(doc)
                    outline = PPTLayoutEngine(self)._extract_outline(doc)
                    ppt_metadata_cache.write(file_path, notes, outline)
                    PPTLayoutEngine(self)._warmup_subset_cache(notes, outline)
                    logger.debug(f"PPT 元数据已缓存: {os.path.basename(file_path)}")
                except Exception as e:
                    logger.warning(f"提取 PPT 元数据缓存失败: {e}")
            return pdf_path
        except Exception as e:
            logger.error(f"生成 PDF 失败: {file_path}, 错误: {e}")
            return None
        finally:
            # 关键：转换完成立即关闭 doc，LO 内存即时释放。
            # 后续页数/预览/打印全部复用磁盘上的 PDF 缓存，不再需要 doc。
            self._dispose_doc(doc)

    def build_print_options(self,params,file_path):
        props = [
            UnoProp(Name="Wait", Value=True),
            UnoProp(Name="Silent", Value=True),
            UnoProp(Name="CopyCount", Value=int(params.copies)),
            UnoProp(Name="Collate", Value=True),
            UnoProp(Name="JobName", Value=os.path.basename(file_path))
        ]
        # 页码范围
        if hasattr(params, 'page_range') and params.page_range:
            props.append(UnoProp(Name="Pages", Value=params.page_range))
        # 双面
        if hasattr(params, 'duplex_mode'):
            mode_map = {DuplexMode.NONE: 0,DuplexMode.LONG_EDGE: 2, DuplexMode.SHORT_EDGE: 3}
            props.append(UnoProp(Name="DuplexMode", Value=mode_map.get(params.duplex_mode, 0)))
        return props

    def build_printer_properties(self, params):
        """构建 UNO 打印属性"""
        props = []
        if params.printer and params.printer not in ["默认", "自动", "Default"]:
            props.append(UnoProp(Name='Name', Value=params.printer))

        # 获取基础尺寸数据
        paper_info = PaperSizeHelper.get_raw_data_by_display_name(params.paper_size)

        # 使用User 自定义格式
        # user_format_enum = uno.Enum("com.sun.star.view.PaperFormat", "USER")
        # props.append(UnoProp(Name="PaperFormat", Value=user_format_enum))
        # 设置方向
        # orient_val = 0
        # if params.orientation != PaperOrientations.AUTO:
        #     orient_val = 1 if params.orientation == PaperOrientations.LANDSCAPE else 0
        #     target_orient = uno.Enum(UNO_CONST['PAPER_ORIENTATION'], 'LANDSCAPE' if orient_val else 'PORTRAIT')
        #     props.append(UnoProp(Name="PaperOrientation", Value=target_orient))

        # 设置纸张格式、大小， 自定义纸张格式
        target_paper_format = uno.Enum(UNO_CONST['PAPER_FORMAT'],paper_info['name'].upper())
        props.append(UnoProp(Name="PaperFormat", Value=target_paper_format))

        # if orient_val == 1:  # Landscape
        #     props.append(UnoProp(Name="PaperSize", Value=UnoSize(int(paper_info['height'])*100, int(paper_info['width'])*100)))
        # else:  # Portrait
        #     props.append(UnoProp(Name="PaperSize", Value=UnoSize(int(paper_info['width'])*100, int(paper_info['height'])*100)))

        return tuple(props)

    def _create_pdf_subset(self, input_pdf_path: str, page_range: str) -> str:
        """
        根据页码范围字符串，从源PDF中提取页面并生成一个新的临时PDF文件。
        
        Args:
            input_pdf_path: 源PDF文件的路径。
            page_range_str: 页码范围字符串，例如 "1-3, 5, 7-9"。
            
        Returns:
            新生成的临时PDF文件的路径。
        """
        if not page_range:
            return input_pdf_path

        doc = fitz.open(input_pdf_path)
        total_pages = doc.page_count
        page_indices = StatsService.get_page_indices(page_range,total_pages)
        
        if not page_indices:
            doc.close()
            raise ValueError("页码范围未选择任何有效页面")

        # 创建新的PDF文档
        new_doc = fitz.open()
        # 按顺序插入页面
        for i in sorted(page_indices):
            new_doc.insert_pdf(doc, from_page=i, to_page=i)
        
        doc.close()

        # 保存为临时文件
        fd, output_pdf_path = tempfile.mkstemp(suffix=".pdf")
        os.close(fd)
        try:
            new_doc.save(output_pdf_path)
        except Exception:
            if os.path.exists(output_pdf_path):
                try: os.unlink(output_pdf_path)
                except Exception: pass
            raise
        finally:
            new_doc.close()
        logger.info(f"已根据页码范围 '{page_range}' 生成临时PDF: {output_pdf_path}")
        return output_pdf_path

    def get_page_count(self, file_path, sheet_index=-1, params: PrintParams = None):
        """
        获取页数。核心策略：一次转换，处处复用。
        - PDF: fitz 直接计数（毫秒级，零 UNO）
        - OFD: 专用解析器
        - Excel: 需要 sheet 名称 → 用完即关地加载 doc，转换+缓存 PDF 后立即关闭
        - PPT/Word/其他: get_or_create_pdf（缓存命中则零加载，未命中转换一次即关闭）
        后续预览/打印直接复用 PDF 缓存，不再加载原始文档。
        """
        self.uno_lock.lock()
        try:
            self._flush_pending_forget()
            if not self.desktop and not self.connect_or_start():
                return -1

            lower = file_path.lower()

            # OFD 直接走专用解析器
            if lower.endswith('.ofd'):
                return DocumentHelper.get_ofd_page_count(file_path)

            # PDF 文件直接用 PyMuPDF 计数
            if lower.endswith('.pdf'):
                f_doc = fitz.open(file_path)
                try:
                    return f_doc.page_count
                finally:
                    f_doc.close()

            # Excel：需要 sheet 名称列表，若指定了 sheet_index，则只统计该 Sheet 的页数
            excel_exts = tuple(SUPPORTED_EXTENSIONS.get("Excel", []))
            if excel_exts and lower.endswith(excel_exts):
                return self._get_excel_page_count(file_path, sheet_index, params)
            # PPT/Word/其他：一次转换（缓存），页数从 PDF 用 fitz 读取
            pdf_path = self.get_or_create_pdf(file_path)
            if not pdf_path:
                return 0
            f_doc = fitz.open(pdf_path)
            try:
                return f_doc.page_count
            finally:
                f_doc.close()
        except Exception as e:
            logger.error(f"获取页数失败: {file_path}, 错误: {e}", exc_info=True)
            return -1
        finally:
            self.uno_lock.unlock()

    def _get_excel_page_count(self, file_path, sheet_index=-1, params: PrintParams = None):
        """Excel 页数统计。

        - sheet_index < 0：统计整个工作簿
        - sheet_index >= 0：只统计指定 Sheet 的页数
        """
        if sheet_index is not None and sheet_index >= 0:
            result = self._count_excel_sheet_by_crop(file_path, sheet_index, params)
            if result is not None:
                return result

        return self._count_excel_whole_workbook(file_path, params)

    # ---------- 单 Sheet：zip 级裁剪后计数 ----------

    def _count_excel_sheet_by_crop(self, file_path, sheet_index, params: PrintParams = None):
        """裁剪成单 Sheet 文件后数页；不可用时返回 None（调用方回退整本路径）。

        Returns:
            (page_count, sheet_names)；不可用返回 None
        """
        ext = os.path.splitext(file_path)[1].lower()
        if ext not in (".xlsx", ".xlsm"):
            return None

        try:
            from services.excel_sheet_crop import crop_to_single_sheet, list_sheets
        except Exception as e:
            logger.debug(f"[页数统计] 裁剪模块不可用: {e}")
            return None

        try:
            sheets = list_sheets(file_path)
        except Exception as e:
            logger.debug(f"[页数统计] 读取 Sheet 列表失败: {e}")
            return None
        if not sheets:
            return None

        # zip 层就能拿到完整 Sheet 名字，不必加载整本
        sheet_names = [s.name for s in sheets]

        if sheet_index >= len(sheets):
            logger.warning(
                f"sheet_index {sheet_index} 超出范围（共 {len(sheets)} 个）")
            sheet_index = len(sheets) - 1

        cropped_path = crop_to_single_sheet(file_path, sheet_index)
        if not cropped_path:
            return None

        doc = None
        try:
            url = uno.systemPathToFileUrl(os.path.abspath(cropped_path))
            props = (UnoProp(Name="Hidden", Value=True),)
            doc = self.desktop.loadComponentFromURL(url, "_blank", 0, props)
            if doc is None:
                return None

            target = doc.getSheets().getByIndex(0)
            if params is not None:
                ExcelLayoutEngine(self).configure_excel_print_settings(
                    doc, params, target_sheet=target
                )

            xr = doc.queryInterface(uno.getTypeByName("com.sun.star.view.XRenderable"))
            page_count = int(xr.getRendererCount(target, ()))
            return (page_count, sheet_names)
        except Exception as e:
            logger.debug(f"[页数统计] 裁剪路径失败，回退整本: {e}")
            return None
        finally:
            if doc is not None:
                doc.close(True)
            if cropped_path and os.path.exists(cropped_path):
                os.unlink(cropped_path)

    # ---------- 整本：保留 doc 于缓存，供预览复用 ----------

    def _count_excel_whole_workbook(self, file_path, params: PrintParams = None):
        """统计整个工作簿的页数，并把 doc 留在单槽缓存里。"""
        doc = self.get_cached_doc(file_path)
        owned = False  # 标记是否临时加载（临时加载的用完要关闭）
        
        if doc is None:
            # 尝试放入缓存
            if self.load_doc_for_cache(file_path):
                doc = self.get_cached_doc(file_path)
            else:
                # 缓存拒绝，降级为临时加载
                doc = self._load_document_safely(file_path, cache=False)
                owned = True
                
        if doc is None:
            logger.error(f"Excel 加载失败，无法统计页数: {file_path}")
            return (0, [])

        try:
            sheet_names = list(doc.getSheets().getElementNames())
            # 用与预览/打印相同的统一参数配置页面样式（含 is_landscape）
            if params is not None:
                ExcelLayoutEngine(self).configure_excel_print_settings(doc, params)
                
            # ---- 用 getRendererCount 直接数页（毫秒级）----
            t2 = time.perf_counter()
            page_count = 0
            xr = doc.queryInterface(uno.getTypeByName("com.sun.star.view.XRenderable"))
            if xr is not None:
                page_count = int(xr.getRendererCount(doc, ()))
                
            # 把数页耗时追加为缓存权重
            if not owned:
                count_cost = time.perf_counter() - t2
                if count_cost > 0.1: # 耗时大于 0.1s 才值得追加，避免微小波动
                    self._doc_cache.update_weight(file_path, count_cost)
                    
            return (page_count, sheet_names)
            
        finally:
            # 如果是临时加载的（未能进缓存），必须用完即关释放内存
            if owned:
                self._dispose_doc(doc)
        
    def get_readonly_property(self):
        props = []
        hid_props = self.get_hidden_property()
        props.append(hid_props[0])

        # ReadOnly
        props.append(UnoProp(Name='ReadOnly', Value=True))
        return props

    def get_hidden_property(self):
        return [UnoProp(Name='Hidden', Value=True)]

    def transform_pdf(
        self,
        input_pdf: str,
        target_width_mm: float,
        target_height_mm: float,
        rotate_angle: int = 0,
        scale_to_fit: bool = False,
        keep_aspect_ratio: bool = True,
        show_border: bool = False,
        margin: float = 2.0,
        dpi: int = 300
    ) -> str:
        """
        智能选择矢量或栅格化布局：
        - 若页面无旋转且 CropBox == MediaBox，使用矢量方案
        - 否则使用栅格化方案
        """
        # 检测页面是否包含变换
        src_doc = fitz.open(input_pdf)
        need_raster = False
        for page in src_doc:
            if page.rotation != 0:
                need_raster = True
                break
            if page.cropbox != page.mediabox:
                need_raster = True
                break
        src_doc.close()

        if need_raster:
            return self._transform_pdf_raster(
                input_pdf, target_width_mm, target_height_mm,
                rotate_angle, scale_to_fit, keep_aspect_ratio,
                show_border, margin, dpi
            )
        else:
            return self._transform_pdf_vector(
                input_pdf, target_width_mm, target_height_mm,
                rotate_angle, scale_to_fit, keep_aspect_ratio,
                show_border, margin
            )

    def _transform_pdf_vector(
        self,
        input_pdf: str,
        target_width_mm: float,
        target_height_mm: float,
        rotate_angle: int,
        scale_to_fit: bool,
        keep_aspect_ratio: bool,
        show_border: bool,
        margin: float
    ) -> str:
        """矢量布局方案（仅适用于无页面级变换的 PDF）"""
        factor = 72 / 25.4
        target_w_pt = target_width_mm * factor
        target_h_pt = target_height_mm * factor

        src_doc = fitz.open(input_pdf)
        dst_doc = fitz.open()

        for i in range(len(src_doc)):
            src_page = src_doc[i]
            src_w = src_page.rect.width
            src_h = src_page.rect.height

            # 根据 rotate_angle 计算逻辑尺寸
            if rotate_angle % 180 == 0:
                logical_w, logical_h = src_w, src_h
            else:
                logical_w, logical_h = src_h, src_w

            if show_border:
                logical_w -= 2*margin
                logical_h -= 2*margin

            # 计算目标矩形
            if scale_to_fit:
                if keep_aspect_ratio:
                    scale = min(target_w_pt / logical_w, target_h_pt / logical_h)
                    content_w = logical_w * scale
                    content_h = logical_h * scale
                else:
                    content_w = target_w_pt
                    content_h = target_h_pt
            else:
                content_w = logical_w
                content_h = logical_h

            x = (target_w_pt - content_w) / 2
            y = (target_h_pt - content_h) / 2
            target_rect = fitz.Rect(x, y, x + content_w, y + content_h)

            new_page = dst_doc.new_page(width=target_w_pt, height=target_h_pt)
            # 源页面无旋转和裁剪偏移，使用 rect 作为 clip 并叠加额外旋转
            new_page.show_pdf_page(
                target_rect,
                src_doc,
                i,
                rotate=rotate_angle,
                clip=src_page.rect
            )

            if show_border:
                border_rect = fitz.Rect(
                    target_rect.x0 - margin, target_rect.y0 - margin,
                    target_rect.x1 + margin, target_rect.y1 + margin
                )
                self._draw_content_border(new_page, border_rect)

        src_doc.close()
        fd, output_pdf_path = tempfile.mkstemp(suffix=".pdf")
        os.close(fd)
        try:
            dst_doc.save(output_pdf_path)
        except Exception:
            if os.path.exists(output_pdf_path):
                try: os.unlink(output_pdf_path)
                except Exception: pass
            raise
        finally:
            dst_doc.close()
        return output_pdf_path

    def _transform_pdf_raster(
        self,
        input_pdf: str,
        target_width_mm: float,
        target_height_mm: float,
        rotate_angle: int,
        scale_to_fit: bool,
        keep_aspect_ratio: bool,
        show_border: bool,
        margin: float,
        dpi: int
    ) -> str:
        """栅格化布局方案（处理包含变换的 PDF）"""
        factor = 72 / 25.4
        target_w_pt = target_width_mm * factor
        target_h_pt = target_height_mm * factor

        src_doc = fitz.open(input_pdf)
        dst_doc = fitz.open()

        for i in range(len(src_doc)):
            src_page = src_doc[i]

            # 获取视觉尺寸（已包含所有变换）
            visual_w = src_page.rect.width
            visual_h = src_page.rect.height

            # 渲染为图像
            pix = src_page.get_pixmap(dpi=dpi)
            img_data = pix.tobytes("png")

            # 计算逻辑尺寸（考虑额外旋转）
            if show_border:
                visual_w -= 2 * margin
                visual_h -= 2 * margin

            if rotate_angle % 180 != 0:
                logical_w, logical_h = visual_h, visual_w
            else:
                logical_w, logical_h = visual_w, visual_h

            if scale_to_fit:
                if keep_aspect_ratio:
                    scale = min(target_w_pt / logical_w, target_h_pt / logical_h)
                    content_w = logical_w * scale
                    content_h = logical_h * scale
                else:
                    content_w = target_w_pt
                    content_h = target_h_pt
            else:
                content_w = logical_w
                content_h = logical_h

            x = (target_w_pt - content_w) / 2
            y = (target_h_pt - content_h) / 2
            target_rect = fitz.Rect(x, y, x + content_w, y + content_h)

            new_page = dst_doc.new_page(width=target_w_pt, height=target_h_pt)
            new_page.insert_image(target_rect, stream=img_data, rotate=rotate_angle)

            if show_border:
                border_rect = fitz.Rect(
                    target_rect.x0 - margin, target_rect.y0 - margin,
                    target_rect.x1 + margin, target_rect.y1 + margin
                )
                self._draw_content_border(new_page, border_rect)

        src_doc.close()
        fd, output_pdf_path = tempfile.mkstemp(suffix=".pdf")
        os.close(fd)
        try:
            dst_doc.save(output_pdf_path)
        except Exception:
            if os.path.exists(output_pdf_path):
                try: os.unlink(output_pdf_path)
                except Exception: pass
            raise
        finally:
            dst_doc.close()
        return output_pdf_path

    def _draw_content_border(self, page, rect, width=0.5):
        """
        为指定的内容区域绘制带内边距的边框
        :param page: fitz.Page 对象
        :param rect: 内容区域的矩形 (fitz.Rect)
        :param width: 边框线宽（pt）
        """
        border_rect = fitz.Rect(
            round(rect.x0 ), 
            round(rect.y0 ), 
            round(rect.x1 ), 
            round(rect.y1)
        )
        page.draw_rect(border_rect,width=width)

    def center_pdf_only(self, input_pdf, target_width_mm, target_height_mm,show_border=False):
        """将 PDF 内容居中到目标纸张（纵向），不缩放，不旋转。"""
        return self.transform_pdf(
            input_pdf, 
            target_width_mm, 
            target_height_mm, 
            rotate_angle=0, 
            scale_to_fit=False,
            show_border=show_border
        )

    def rotate_pdf_only(self, input_pdf, target_width_mm, target_height_mm,show_border=False):
        """仅将 PDF 内容旋转 90 度并居中，纸张保持纵向尺寸。"""
        return self.transform_pdf(
            input_pdf, 
            target_width_mm, 
            target_height_mm, 
            rotate_angle=90, 
            scale_to_fit=False,
            show_border=show_border
        )

    def scale_pdf_vector(self, input_pdf, target_width_mm, target_height_mm, target_is_landscape,show_border=False):
        """
        将 PDF 页面缩放到目标纸张尺寸。
        如果 target_is_landscape 为 True，则内容旋转 90 度。
        """
        rotate_angle = 90 if target_is_landscape else 0
        return self.transform_pdf(
            input_pdf, 
            target_width_mm, 
            target_height_mm, 
            rotate_angle=rotate_angle, 
            scale_to_fit=True,
            keep_aspect_ratio=True,
            show_border=show_border
        )
    
    def _get_document_type(self,file_path, doc):
        if not doc: 
            if file_path and file_path.lower().endswith('.ofd'):
                return 'writer'
            return None
        if doc.supportsService("com.sun.star.text.TextDocument"): return "writer"
        if doc.supportsService("com.sun.star.drawing.DrawingDocument"): return "draw"
        if doc.supportsService("com.sun.star.sheet.SpreadsheetDocument"): return "calc"
        if doc.supportsService("com.sun.star.presentation.PresentationDocument"): return "impress"
        return "unknown"

    def get_printer_list(self, force_refresh=False):
        """获取打印机列表 (带缓存)"""
        current_time = time.time()
        if not force_refresh and self._printer_cache and (current_time - self._cache_time) < 10:
            return self._printer_cache

        printers = []
        try:
            if not self.desktop and not self.connect_or_start():
                return ["未连接服务"]
            ps = self.local_ctx.ServiceManager.createInstanceWithContext("com.sun.star.awt.PrinterServer", self.local_ctx)
            printers = [str(n) for n in ps.getPrinterNames()]
        except:
            printers = [DEFAULT_PRINTER_ID]
        
        self._printer_cache = printers
        self._cache_time = current_time
        return printers

    def export_doc_to_pdf(self,doc):
        """
        通用的文档转 PDF 方法，自动识别文档类型并匹配正确的过滤器
        """
        filter_name = "writer_pdf_Export"  # 默认为 Writer
        if doc.supportsService("com.sun.star.sheet.SpreadsheetDocument"):
            filter_name = "calc_pdf_Export"
        elif doc.supportsService("com.sun.star.presentation.PresentationDocument"):
            filter_name = "impress_pdf_Export"
        elif doc.supportsService("com.sun.star.drawing.DrawingDocument"):
            filter_name = "draw_pdf_Export"
        tmp_file = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False,
                                               dir=UNO_CONST["PDF_CACHE_DIR"])
        tmp_path = tmp_file.name
        tmp_file.close()
        # 执行导出
        out_url = uno.systemPathToFileUrl(os.path.abspath(tmp_path))
        export_props = (UnoProp(Name="FilterName", Value=filter_name),)
        doc.storeToURL(out_url, export_props)
    
        return tmp_path

    # ================= 4. 清理 =================

    def shutdown(self):
        logger.info("正在关闭 UnoConnectorService...")
        self.is_ipc_server = False
        if self.ipc_socket:self.ipc_socket.close()
        if self.is_temp_instance and self.process:
            logger.info("终止临时 LO 进程...")
            try:
                self.process.terminate()
                self.process.wait(timeout=5)
            except:
                self.process.kill()
            finally:
                self.process = None
        # 清理 doc/PDF 缓存
        try:
            self._doc_cache.clear()
            self._pdf_cache.clear()
        except Exception:
            pass

        # 清理临时目录
        if self.temp_profile_dir and os.path.exists(self.temp_profile_dir):
            try:
                shutil.rmtree(self.temp_profile_dir)
                logger.info(f"已清理临时目录: {self.temp_profile_dir}")
            except Exception as e:
                logger.error(f"清理目录失败: {e}")
        
        self.desktop = None
        self.local_ctx = None
        logger.info("UnoConnectorService 已关闭")

    def __del__(self):
        self.shutdown()

# 全局单例
lo_service = UnoConnectorService()