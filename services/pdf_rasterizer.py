# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.
"""
PdfRasterizer - 一体化 PDF 栅格化与复杂裁剪检测。
"""
import fitz
import pypdfium2 as pdfium
import os
import tempfile
import time
import io
from concurrent.futures import ProcessPoolExecutor
from typing import List

from log.logger import get_logger

logger = get_logger('PdfRasterizer')


# ---------- 模块级渲染函数（必须可被 pickle，供子进程调用）----------
def _render_chunk(args):
    """子进程渲染一段页：独立 open -> 逐页 render -> 返回 [(idx, w, h, jpeg_bytes), ...]。"""
    src_pdf, indices, scale, jpg_quality, grayscale = args
    out = []
    pdf = pdfium.PdfDocument(src_pdf)
    try:
        for idx in indices:
            page = pdf[idx]
            w, h = page.get_size()                      # 单位 pt
            bitmap = page.render(scale=scale, grayscale=grayscale)
            pil_image = bitmap.to_pil()
            buf = io.BytesIO()
            pil_image.save(buf, format='JPEG', quality=jpg_quality)
            out.append((idx, w, h, buf.getvalue()))
            bitmap.close()
    finally:
        pdf.close()
    return out


class PdfRasterizer:
    def __init__(self, dpi=150, jpg_quality=60, max_workers=4, logger_=None,
                 parallel=True, grayscale=False):
        """
        Args:
            dpi: 渲染分辨率。
            jpg_quality: JPEG 质量，60 对白底黑字足够、编码快。
            max_workers: 并行度（进程数）。建议 = min(CPU 核数, 4~8)。
            parallel: 是否启用并行渲染。False=串行；True=多进程并行。
            grayscale: 是否按灰度渲染。黑白/单色文档=True 可显著提速并瘦身；
                       含彩色内容请改 False。
        """
        self.dpi = dpi
        self.jpg_quality = jpg_quality
        self.max_workers = max_workers
        self.parallel = parallel
        self.grayscale = grayscale
        self.logger = logger_ or logger

    def rasterize_if_needed(self, src_pdf: str, dst_pdf: str = None) -> str:
        """检测 PDF 是否含 LibreOffice 无法处理的复杂裁剪；有则栅格化。

        返回：
            - 需要栅格化且成功：新生成的栅格化 PDF 路径。
            - 无需栅格化 / 非 PDF / 页数为 0 / 异常：原样返回入参 src_pdf。
        日志全部在本方法内输出，调用方无需重复打印。
        """
        if not src_pdf.lower().endswith('.pdf'):
            return src_pdf

        t0 = time.perf_counter()

        if not self._has_inner_clips(src_pdf):
            self.logger.info(f'[RASTER] PDF 无需栅格化，沿用原文件: {os.path.basename(src_pdf)}')
            return src_pdf

        try:
            with fitz.open(src_pdf) as src_doc:
                page_count = src_doc.page_count
        except Exception as e:
            self.logger.error(f'无法打开 PDF 进行栅格化，沿用原文件: {e}')
            return src_pdf

        if page_count == 0:
            self.logger.info(
                f'[RASTER] PDF 页数为 0，沿用原文件: {os.path.basename(src_pdf)}')
            return src_pdf

        if pdfium is None:
            self.logger.warning('[RASTER] 缺少 pypdfium2，跳过栅格化，沿用原 PDF')
            return src_pdf

        try:
            n_proc = max(1, min(self.max_workers, page_count))
            use_parallel = bool(self.parallel and n_proc > 1)
            mode = '并行(多进程)' if use_parallel else '串行'

            self.logger.info(
                f'[RASTER] 开始栅格化 (pypdfium2): {page_count} 页, DPI={self.dpi}, '
                f'灰度={self.grayscale}, 并行度={n_proc if use_parallel else 1}, 模式={mode}...')

            scale = self.dpi / 72.0
            pages_data = [None] * page_count

            if use_parallel:
                # 交错分段（page % n_proc）做负载均衡；每个进程独立 open，无共享状态
                chunks = [[] for _ in range(n_proc)]
                for idx in range(page_count):
                    chunks[idx % n_proc].append(idx)
                tasks = [(src_pdf, c, scale, self.jpg_quality, self.grayscale)
                         for c in chunks if c]
                done = 0
                with ProcessPoolExecutor(max_workers=n_proc) as ex:
                    for result in ex.map(_render_chunk, tasks):
                        for idx, w, h, data in result:
                            pages_data[idx] = (w, h, data)
                        done += len(result)
                        self.logger.info(f'[RASTER] 进度: {done}/{page_count} 页...')
            else:
                # 串行（最稳兜底）
                pdf = pdfium.PdfDocument(src_pdf)
                try:
                    for idx in range(page_count):
                        page = pdf[idx]
                        w, h = page.get_size()
                        bitmap = page.render(scale=scale, grayscale=self.grayscale)
                        pil_image = bitmap.to_pil()
                        buf = io.BytesIO()
                        pil_image.save(buf, format='JPEG', quality=self.jpg_quality)
                        pages_data[idx] = (w, h, buf.getvalue())
                        bitmap.close()
                        if (idx + 1) % 50 == 0 or idx + 1 == page_count:
                            self.logger.info(f'[RASTER] 进度: {idx + 1}/{page_count} 页...')
                finally:
                    pdf.close()

            # 组装新 PDF：对已编码的 JPEG 流再 deflate 没有收益，反而耗时
            dst_doc = fitz.open()
            for w, h, img_data in pages_data:
                new_page = dst_doc.new_page(width=w, height=h)
                new_page.insert_image(new_page.rect, stream=img_data)

            if dst_pdf is None:
                fd, dst_pdf = tempfile.mkstemp(suffix='.pdf', prefix='raster_')
                os.close(fd)

            dst_doc.save(dst_pdf, garbage=1, deflate_images=False, deflate=False)
            dst_doc.close()

            cost = time.perf_counter() - t0
            file_size_mb = os.path.getsize(dst_pdf) / (1024 * 1024)
            self.logger.info(
                f'[RASTER] 已使用栅格化 PDF: {os.path.basename(src_pdf)} -> '
                f'{os.path.basename(dst_pdf)} | {page_count} 页 | '
                f'体积={file_size_mb:.1f}MB | 耗时={cost:.2f}s')
            return dst_pdf

        except Exception as e:
            self.logger.error(f'[RASTER] 栅格化异常，回退原 PDF: {e}', exc_info=True)
            return src_pdf

    # ================= 内部实现 (Clip 检测) =================

    def _has_inner_clips(self, pdf_path: str) -> bool:
        """快速扫描 PDF 前几页，判断是否存在内层 Clip 以决定是否栅格化。"""
        try:
            doc = fitz.open(pdf_path)
            check_pages = min(doc.page_count, 5)
            for i in range(check_pages):
                if self._extract_clips(doc[i]):
                    doc.close()
                    return True
            doc.close()
        except Exception as e:
            self.logger.warning(f'[RASTER] 裁剪检测失败，默认需要栅格化: {e}')
            return True
        return False

    def _extract_clips(self, page) -> List[fitz.Rect]:
        """从内容流中提取内层 clip 矩形（忽略整页伪 clip）。"""
        doc = page.parent
        xrefs = page.get_contents() or []
        if not xrefs:
            return []

        raw = b''
        for x in xrefs:
            try:
                s = doc.xref_stream(x)
                if s:
                    raw += s + b'\n'
            except Exception:
                pass
        if not raw:
            return []

        H = page.rect.height
        page_w = page.rect.width
        page_h = page.rect.height

        ctm = fitz.Matrix(1, 0, 0, 1, 0, 0)
        state_stack = []
        clip_stack = []
        all_clips = []
        last_re = None
        num_buf = []

        for t in raw.split():
            try:
                num_buf.append(float(t.decode('latin-1')))
                continue
            except (ValueError, UnicodeDecodeError):
                pass

            op = t
            if op == b'q':
                state_stack.append((fitz.Matrix(ctm.a, ctm.b, ctm.c, ctm.d, ctm.e, ctm.f), len(clip_stack)))
                num_buf = []
                continue
            if op == b'Q':
                if state_stack:
                    saved_ctm, saved_n = state_stack.pop()
                    ctm = saved_ctm
                    del clip_stack[saved_n:]
                num_buf = []
                continue
            if op == b'cm':
                if len(num_buf) == 6:
                    ctm = ctm * fitz.Matrix(*num_buf)
                num_buf = []
                continue
            if op == b're':
                if len(num_buf) == 4:
                    x, y, w, h = num_buf
                    pts = []
                    for px, py in [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]:
                        tx = ctm.a * px + ctm.c * py + ctm.e
                        ty = ctm.b * px + ctm.d * py + ctm.f
                        pts.append((tx, H - ty))
                    xs = [p[0] for p in pts]
                    ys = [p[1] for p in pts]
                    last_re = fitz.Rect(min(xs), min(ys), max(xs), max(ys))
                num_buf = []
                continue
            if op in (b'W', b'W*'):
                if last_re is not None:
                    clip_stack.append(last_re)
                    if not (last_re.width > page_w * 0.95 and last_re.height > page_h * 0.95):
                        all_clips.append(last_re)
                    last_re = None
                num_buf = []
                continue
            if op == b'n':
                last_re = None
                num_buf = []
                continue
            if op in (b'S', b's', b'f', b'f*', b'B', b'B*', b'b', b'b*'):
                last_re = None
            num_buf = []

        return all_clips
