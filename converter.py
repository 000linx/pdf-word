import os
import gc
import time
import logging
import threading
import traceback
from pathlib import Path
from typing import Callable, Optional, List, Tuple

logger = logging.getLogger(__name__)

_CJK_FONTS_REGISTERED = False
_CJK_FONT_NAME = None


class ConversionError(Exception):
    pass


def _ensure_cjk_fonts_registered():
    global _CJK_FONTS_REGISTERED, _CJK_FONT_NAME
    if _CJK_FONTS_REGISTERED:
        return _CJK_FONT_NAME

    try:
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont

        font_dirs = [
            r"C:\Windows\Fonts",
        ]
        local_appdata = os.environ.get("LOCALAPPDATA", "")
        if local_appdata:
            font_dirs.append(os.path.join(local_appdata, r"Microsoft\Windows\Fonts"))

        cjk_keywords = [
            'simsun', 'simhei', 'msyh', 'simkai', 'simfang',
            'deng', 'mingliu', 'msjh', 'kaiu', 'yahei',
            'stsong', 'stkaiti', 'stxihei', 'stfangso',
            '方正', '楷体', '宋体', '黑体', '雅黑', 'simsun',
        ]

        for fd in font_dirs:
            if not os.path.exists(fd):
                continue
            for entry in os.scandir(fd):
                if not entry.is_file():
                    continue
                name_lower = entry.name.lower()
                ext = os.path.splitext(name_lower)[1]
                if ext not in ('.ttf', '.ttc', '.otf'):
                    continue
                if not any(kw.lower() in name_lower for kw in cjk_keywords):
                    continue
                try:
                    font_name = f"CJK_{os.path.splitext(entry.name)[0][:12]}"
                    font_path = entry.path
                    if ext == '.ttc':
                        pdfmetrics.registerFont(TTFont(font_name, font_path, subfontIndex=0))
                    else:
                        pdfmetrics.registerFont(TTFont(font_name, font_path))
                    pdfmetrics.registerFont(TTFont(font_name + "B", font_path))
                    _CJK_FONT_NAME = font_name
                    _CJK_FONTS_REGISTERED = True
                    return _CJK_FONT_NAME
                except Exception:
                    continue

        _CJK_FONTS_REGISTERED = True
        return None
    except ImportError:
        _CJK_FONTS_REGISTERED = True
        return None


class PDFToWordConverter:
    def __init__(self, progress_callback: Optional[Callable[[int, str], None]] = None,
                 disk_optimizer=None, memory_guard=None):
        self.progress_callback = progress_callback
        self.disk_optimizer = disk_optimizer
        self.memory_guard = memory_guard
        self._resources_to_cleanup = []

    def _report_progress(self, percent: int, message: str):
        if self.progress_callback:
            self.progress_callback(percent, message)

    def convert(self, pdf_path: str, output_path: Optional[str] = None) -> str:
        if not os.path.exists(pdf_path):
            raise ConversionError(f"文件不存在: {pdf_path}")

        if not pdf_path.lower().endswith('.pdf'):
            raise ConversionError(f"不是有效的PDF文件: {pdf_path}")

        if output_path is None:
            output_path = str(Path(pdf_path).with_suffix('.docx'))

        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)

        file_size_mb = os.path.getsize(pdf_path) / (1024 * 1024)
        self._report_progress(0, f"正在解析: {os.path.basename(pdf_path)} ({file_size_mb:.1f}MB)")

        staged_input = pdf_path
        temp_files = []

        try:
            if self.disk_optimizer and file_size_mb < 100:
                try:
                    staged_input = self.disk_optimizer.stage_input_file(pdf_path)
                    if staged_input != pdf_path:
                        temp_files.append(staged_input)
                        self._report_progress(2, "已缓存到内存文件系统")
                except Exception:
                    staged_input = pdf_path

            from pdf2docx import Converter as PDFConverter

            self._report_progress(10, "正在分析PDF结构...")
            self._report_progress(50, "正在转换页面...")

            cv = PDFConverter(staged_input)
            self._resources_to_cleanup.append(cv)

            cv.convert(output_path, start=0, end=None)
            cv.close()
            self._resources_to_cleanup.remove(cv)
            cv = None

            self._report_progress(95, "正在完成收尾工作...")
            self._cleanup_resources()
            self._report_progress(100, f"转换完成: {os.path.basename(output_path)}")

            return output_path

        except ImportError as ie:
            missing = []
            for dep in ["pdf2docx", "fitz", "pymupdf", "lxml", "PyPDF2"]:
                try:
                    __import__(dep)
                except ImportError:
                    missing.append(dep)
            detail = "、".join(missing) if missing else str(ie)
            raise ConversionError(
                f"PDF转Word引擎不完整，缺少核心依赖: {detail}\n"
                f"请确保已安装: pip install pdf2docx pymupdf lxml PyPDF2\n"
                f"原始错误: {ie}"
            )
        except Exception as e:
            logger.error(f"PDF转Word失败: {traceback.format_exc()}")
            self._cleanup_resources()
            raise ConversionError(f"PDF转Word失败: {str(e)}")
        finally:
            for tf in temp_files:
                if self.disk_optimizer:
                    self.disk_optimizer.remove_temp(tf)
                else:
                    try:
                        os.remove(tf)
                    except Exception:
                        pass

    def _cleanup_resources(self):
        for res in self._resources_to_cleanup:
            try:
                if hasattr(res, 'close'):
                    res.close()
            except Exception:
                pass
        self._resources_to_cleanup.clear()
        gc.collect()
        gc.collect()


class WordToPDFConverter:
    def __init__(self, progress_callback: Optional[Callable[[int, str], None]] = None,
                 disk_optimizer=None, memory_guard=None):
        self.progress_callback = progress_callback
        self.disk_optimizer = disk_optimizer
        self.memory_guard = memory_guard
        self._resources_to_cleanup = []

    def _report_progress(self, percent: int, message: str):
        if self.progress_callback:
            self.progress_callback(percent, message)

    def convert(self, docx_path: str, output_path: Optional[str] = None) -> str:
        if not os.path.exists(docx_path):
            raise ConversionError(f"文件不存在: {docx_path}")

        ext = docx_path.lower()
        if not (ext.endswith('.docx') or ext.endswith('.doc')):
            raise ConversionError(f"不是有效的Word文件: {docx_path}")

        if output_path is None:
            output_path = str(Path(docx_path).with_suffix('.pdf'))

        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)

        file_size_mb = os.path.getsize(docx_path) / (1024 * 1024)
        self._report_progress(0, f"正在处理: {os.path.basename(docx_path)} ({file_size_mb:.1f}MB)")

        if self.disk_optimizer:
            cached = self.disk_optimizer.check_cache(docx_path, "word2pdf")
            if cached and os.path.exists(cached):
                import shutil
                shutil.copy2(cached, output_path)
                self._report_progress(100, f"缓存命中: {os.path.basename(output_path)}")
                self._cleanup_resources()
                return output_path

        errors = []
        result, detail = self._try_word_com(docx_path, output_path)
        if result:
            self._cache_result(docx_path, result)
            return result
        errors.append(f"Microsoft Word COM: {detail}")

        result, detail = self._try_libreoffice(docx_path, output_path)
        if result:
            self._cache_result(docx_path, result)
            return result
        errors.append(f"LibreOffice 命令行: {detail}")

        result, detail = self._try_python_fallback(docx_path, output_path)
        if result:
            self._cache_result(docx_path, result)
            return result
        errors.append(f"纯Python回退: {detail}")

        raise ConversionError(
            f"Word转PDF失败，所有转换引擎均不可用:\n"
            + "\n".join(f"  - {e}" for e in errors)
            + "\n\n请确保已安装 Microsoft Word 或 LibreOffice。"
        )

    def _cache_result(self, source_path: str, converted_path: str):
        if self.disk_optimizer and os.path.exists(converted_path):
            try:
                self.disk_optimizer.update_cache(source_path, converted_path, "word2pdf")
            except Exception:
                pass

    def _cleanup_resources(self):
        for res in self._resources_to_cleanup:
            try:
                if hasattr(res, 'close'):
                    res.close()
            except Exception:
                pass
        self._resources_to_cleanup.clear()
        gc.collect()
        gc.collect()

    def _try_word_com(self, docx_path: str, output_path: str) -> tuple:
        word = None
        doc = None
        try:
            import pythoncom
            pythoncom.CoInitialize()

            import win32com.client

            self._report_progress(5, "尝试使用 Microsoft Word 引擎...")

            try:
                word = win32com.client.Dispatch("Word.Application")
            except Exception as e:
                return (None, f"无法启动 Word Application: {str(e)[:150]}")

            word.Visible = False
            word.DisplayAlerts = 0

            abs_docx = os.path.abspath(docx_path)
            abs_output = os.path.abspath(output_path)

            self._report_progress(20, "正在打开文档...")

            try:
                doc = word.Documents.Open(abs_docx, ReadOnly=True)
            except Exception as e:
                self._safe_quit_word(word)
                word = None
                return (None, f"无法打开文档: {str(e)[:150]}")

            self._report_progress(50, "正在导出为PDF...")

            try:
                doc.ExportAsFixedFormat(abs_output, 17)
            except Exception as e:
                self._safe_close_doc(doc)
                doc = None
                self._safe_quit_word(word)
                word = None
                return (None, f"ExportAsFixedFormat 失败: {str(e)[:150]}")

            self._report_progress(85, "正在关闭文档...")
            self._safe_close_doc(doc)
            doc = None

            self._safe_quit_word(word)
            word = None

            if os.path.exists(output_path):
                self._report_progress(100, f"转换完成: {os.path.basename(output_path)}")
                return (output_path, "")
            else:
                return (None, "转换后文件未生成")

        except ImportError as e:
            return (None, f"缺少依赖: {str(e)}")
        except Exception as e:
            logger.error(f"Word COM error: {traceback.format_exc()}")
            return (None, f"COM异常: {str(e)[:150]}")
        finally:
            try:
                if doc is not None:
                    self._safe_close_doc(doc)
            except Exception:
                pass
            try:
                if word is not None:
                    self._safe_quit_word(word)
            except Exception:
                pass
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def _safe_close_doc(self, doc):
        try:
            doc.Close(False)
        except Exception:
            try:
                doc.Close()
            except Exception:
                try:
                    doc.Saved = True
                    doc.Close()
                except Exception:
                    pass

    def _safe_quit_word(self, word):
        try:
            word.Quit()
        except Exception:
            try:
                word.Application.Quit()
            except Exception:
                pass

    def _try_libreoffice(self, docx_path: str, output_path: str) -> tuple:
        try:
            import subprocess
            import shutil

            libreoffice_paths = [
                r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                r"C:\LibreOffice\program\soffice.exe",
                r"C:\Program Files\LibreOffice24\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice24\program\soffice.exe",
                r"C:\Program Files\LibreOffice25\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice25\program\soffice.exe",
            ]

            for extra_dir in [os.environ.get("ProgramFiles", ""),
                              os.environ.get("ProgramFiles(x86)", ""),
                              os.environ.get("ProgramW6432", "")]:
                if extra_dir:
                    lo_dir = os.path.join(extra_dir, "LibreOffice", "program", "soffice.exe")
                    if lo_dir not in libreoffice_paths:
                        libreoffice_paths.append(lo_dir)

            lo_exe = shutil.which("soffice") or shutil.which("libreoffice")
            if lo_exe:
                libreoffice_paths.insert(0, lo_exe)

            lo_exe = None
            for path in libreoffice_paths:
                if os.path.exists(path):
                    lo_exe = path
                    break

            if not lo_exe:
                searched = ", ".join(libreoffice_paths[:5])
                return (None, f"未检测到 LibreOffice (已搜索: {searched}...)")

            self._report_progress(10, "尝试使用 LibreOffice 引擎转换...")
            self._report_progress(30, "正在调用 LibreOffice 进行转换...")

            output_dir = os.path.dirname(output_path) or os.path.dirname(docx_path)
            abs_docx = os.path.abspath(docx_path)

            cmd = [
                lo_exe,
                "--headless",
                "--norestore",
                "--convert-to", "pdf",
                "--outdir", output_dir,
                abs_docx,
            ]

            result = subprocess.run(
                cmd,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.PIPE,
                text=True,
                timeout=120,
            )

            expected_pdf = str(Path(output_dir) / (Path(docx_path).stem + ".pdf"))
            if os.path.exists(expected_pdf):
                if os.path.abspath(expected_pdf) != os.path.abspath(output_path):
                    if os.path.exists(output_path):
                        os.remove(output_path)
                    try:
                        os.rename(expected_pdf, output_path)
                    except OSError:
                        shutil.move(expected_pdf, output_path)
                self._report_progress(100, f"转换完成: {os.path.basename(output_path)}")
                return (output_path, "")
            else:
                stderr_info = result.stderr[:200] if result.stderr else "无错误输出"
                return (None, f"LibreOffice 未生成输出 (返回码:{result.returncode}): {stderr_info}")

        except subprocess.TimeoutExpired:
            return (None, "LibreOffice 命令超时 (120秒)")
        except Exception as e:
            detail = str(e)[:200]
            self._report_progress(0, f"LibreOffice 引擎不可用: {detail}")
            logger.error(f"LibreOffice error: {traceback.format_exc()}")
        return (None, "LibreOffice 调用失败或未安装")

    def _try_python_fallback(self, docx_path: str, output_path: str) -> tuple:
        try:
            from docx import Document
            from reportlab.lib.pagesizes import A4
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.lib.units import mm
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
            from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT

            self._report_progress(5, "使用纯Python引擎转换（不保留表格和图片）...")

            cjk_font = _ensure_cjk_fonts_registered()
            if cjk_font:
                self._report_progress(8, f"已加载中文字体: {cjk_font}")

            doc = Document(docx_path)
            self._resources_to_cleanup.append(doc)

            pdf = SimpleDocTemplate(
                output_path,
                pagesize=A4,
                rightMargin=20 * mm,
                leftMargin=20 * mm,
                topMargin=20 * mm,
                bottomMargin=20 * mm,
            )

            styles = getSampleStyleSheet()

            normal_kwargs = dict(fontSize=11, leading=18, spaceAfter=6)
            heading_kwargs = dict(fontSize=16, leading=24, spaceAfter=12, spaceBefore=12)

            if cjk_font:
                normal_kwargs['fontName'] = cjk_font
                heading_kwargs['fontName'] = cjk_font

            try:
                normal_style = ParagraphStyle('CustomNormal', parent=styles['Normal'],
                                              **normal_kwargs)
            except Exception:
                normal_style = styles['Normal']

            try:
                heading_style = ParagraphStyle('CustomHeading', parent=styles['Heading1'],
                                               **heading_kwargs)
            except Exception:
                heading_style = styles['Heading1']

            elements = []
            total_paras = len(doc.paragraphs)

            batch_size = 50
            for batch_start in range(0, total_paras, batch_size):
                batch_end = min(batch_start + batch_size, total_paras)
                batch = doc.paragraphs[batch_start:batch_end]

                for i_offset, para in enumerate(batch):
                    i = batch_start + i_offset
                    if i % 10 == 0:
                        pct = 10 + int(80 * i / max(total_paras, 1))
                        self._report_progress(pct, f"正在处理段落 {i+1}/{total_paras}...")

                    text = para.text.strip()
                    if not text:
                        elements.append(Spacer(1, 6))
                        continue

                    try:
                        if para.style and para.style.name and 'heading' in para.style.name.lower():
                            pstyle = heading_style
                        else:
                            pstyle = normal_style

                        safe_text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                        elements.append(Paragraph(safe_text, pstyle))
                    except Exception:
                        safe_text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                        elements.append(Paragraph(safe_text, normal_style))

                if self._resources_to_cleanup:
                    del batch
                    gc.collect()

            self._report_progress(95, "正在生成PDF文件...")
            pdf.build(elements)

            del elements
            gc.collect()

            self._report_progress(100, f"转换完成（纯Python引擎）: {os.path.basename(output_path)}")
            self._cleanup_resources()
            return (output_path, "")

        except ImportError as e:
            self._cleanup_resources()
            return (None, f"缺少依赖库: {str(e)}")
        except Exception as e:
            detail = str(e)[:200]
            self._report_progress(0, f"纯Python引擎转换失败: {detail}")
            logger.error(f"Python fallback error: {traceback.format_exc()}")
            self._cleanup_resources()
        return (None, "纯Python引擎转换失败")


class OptimizedBatchConverter:
    def __init__(self, progress_callback: Optional[Callable[[int, str], None]] = None,
                 max_concurrent: int = None):
        self.progress_callback = progress_callback
        self._cancel_event = threading.Event()
        self._disk_optimizer = None
        self._memory_guard = None
        self._scheduler = None
        self._max_concurrent = max_concurrent
        self._monitor = None
        self._metrics_collector = None
        self._initialized = False

    def _ensure_initialized(self):
        if self._initialized:
            return
        self._initialized = True

        from cache_manager import DiskIOOptimizer
        from memory_optimizer import MemoryGuard
        from task_scheduler import TaskScheduler

        self._disk_optimizer = DiskIOOptimizer(enable_tmpfs=True, enable_cache=True)
        self._disk_optimizer.initialize()

        self._memory_guard = MemoryGuard(limit_percent=80)
        self._memory_guard.start_monitoring()

        self._scheduler = TaskScheduler(max_concurrent=self._max_concurrent)
        self._scheduler.start()

        from resource_monitor import MetricsCollector
        self._metrics_collector = MetricsCollector()

    def cancel(self):
        self._cancel_event.set()
        if self._scheduler:
            try:
                self._scheduler.stop(wait=False)
            except Exception:
                pass

    def _report_progress(self, percent: int, message: str):
        if self.progress_callback:
            self.progress_callback(percent, message)

    def get_metrics(self):
        if self._metrics_collector:
            return self._metrics_collector.get_summary()
        return {}

    def get_stats(self):
        stats = {
            "scheduler": self._scheduler.get_stats() if self._scheduler else {},
            "disk_io": self._disk_optimizer.get_stats() if self._disk_optimizer else {},
            "memory_guard_tracked": self._memory_guard.tracked_count if self._memory_guard else 0,
            "memory_guard_freed": self._memory_guard.freed_count if self._memory_guard else 0,
        }
        return stats

    def convert_batch(
        self,
        file_list: List[str],
        output_dir: str,
        conversion_type: str,
    ) -> Tuple[List[str], List[Tuple[str, str]]]:
        self._ensure_initialized()

        successes: List[str] = []
        failures: List[Tuple[str, str]] = []
        success_lock = threading.Lock()

        total = len(file_list)

        results_lock = threading.Lock()
        task_results: List[tuple] = []
        completed_count = [0]

        def convert_single(file_path: str, idx: int) -> bool:
            if self._cancel_event.is_set():
                return False

            base_progress = int((idx / max(total, 1)) * 100)

            def file_progress(pct, msg):
                overall = base_progress + int(pct / max(total, 1))
                self._report_progress(min(overall, 100), f"[{idx+1}/{total}] {msg}")

            file_size_mb = os.path.getsize(file_path) / (1024 * 1024)

            monitor = None
            try:
                from resource_monitor import ResourceMonitor
                monitor = ResourceMonitor(sampling_interval=0.5)
                monitor.start()
            except Exception:
                pass

            try:
                if conversion_type == "pdf2word":
                    converter = PDFToWordConverter(
                        progress_callback=file_progress,
                        disk_optimizer=self._disk_optimizer,
                        memory_guard=self._memory_guard,
                    )
                    output_name = Path(file_path).stem + ".docx"
                    output_path = os.path.join(output_dir, output_name)
                    result = converter.convert(file_path, output_path)

                    cached_path = self._disk_optimizer.check_cache(file_path, "pdf2word")
                    if not cached_path and os.path.exists(result):
                        self._disk_optimizer.update_cache(file_path, result, "pdf2word")

                elif conversion_type == "word2pdf":
                    converter = WordToPDFConverter(
                        progress_callback=file_progress,
                        disk_optimizer=self._disk_optimizer,
                        memory_guard=self._memory_guard,
                    )
                    output_name = Path(file_path).stem + ".pdf"
                    output_path = os.path.join(output_dir, output_name)
                    result = converter.convert(file_path, output_path)

                else:
                    with success_lock:
                        failures.append((file_path, f"不支持的转换类型: {conversion_type}"))
                    return False

                with success_lock:
                    successes.append(result)

                if monitor:
                    metrics = monitor.stop()
                    metrics.input_path = file_path
                    metrics.output_path = result
                    metrics.file_size_mb = file_size_mb
                    metrics.conversion_type = conversion_type
                    from resource_monitor import ConversionMetrics
                    combined = ConversionMetrics(
                        input_path=file_path,
                        output_path=result,
                        file_size_mb=file_size_mb,
                        conversion_type=conversion_type,
                        duration_seconds=metrics.duration_seconds,
                        peak_memory_mb=metrics.peak_memory_mb,
                        avg_cpu_percent=metrics.avg_cpu_percent,
                        peak_cpu_percent_info=metrics.peak_cpu_percent_info,
                        avg_memory_mb=metrics.avg_memory_mb,
                        total_disk_read_mb=metrics.total_disk_read_mb,
                        total_disk_write_mb=metrics.total_disk_write_mb,
                        snapshots=metrics.snapshots,
                    )
                    if self._metrics_collector:
                        self._metrics_collector.add(combined)

                return True

            except ConversionError as e:
                with success_lock:
                    failures.append((file_path, str(e)))
                return False
            except Exception as e:
                logger.error(f"转换异常: {traceback.format_exc()}")
                with success_lock:
                    failures.append((file_path, f"未知错误: {str(e)}"))
                return False
            finally:
                converter._cleanup_resources()
                del converter
                gc.collect()
                gc.collect()
                if monitor:
                    try:
                        monitor.stop()
                    except Exception:
                        pass

                with results_lock:
                    completed_count[0] += 1

        task_ids = []
        for idx, file_path in enumerate(file_list):
            if self._cancel_event.is_set():
                break
            if self._scheduler:
                tid = self._scheduler.submit(convert_single, file_path, idx)
                task_ids.append(tid)
            else:
                convert_single(file_path, idx)

        if self._scheduler and task_ids:
            self._scheduler.wait_all()

        successes.sort()
        failures.sort(key=lambda x: x[0])

        self._report_progress(100, f"批量转换完成: 成功 {len(successes)} / 失败 {len(failures)}")
        return successes, failures

    def cleanup(self):
        if self._scheduler:
            self._scheduler.stop(wait=True)
        if self._disk_optimizer:
            self._disk_optimizer.cleanup()
        if self._memory_guard:
            self._memory_guard.stop_monitoring()
        gc.collect()
        gc.collect()


class BatchConverter:
    def __init__(self, progress_callback: Optional[Callable[[int, str], None]] = None,
                 use_optimized: bool = True, max_concurrent: int = None):
        self._use_optimized = use_optimized
        if use_optimized:
            self._impl = OptimizedBatchConverter(
                progress_callback=progress_callback,
                max_concurrent=max_concurrent,
            )
        else:
            self._impl = _LegacyBatchConverter(progress_callback=progress_callback)

        self.progress_callback = progress_callback

    def cancel(self):
        self._impl.cancel()

    def _report_progress(self, percent: int, message: str):
        if self.progress_callback:
            self.progress_callback(percent, message)

    def convert_batch(
        self,
        file_list: List[str],
        output_dir: str,
        conversion_type: str,
    ) -> Tuple[List[str], List[Tuple[str, str]]]:
        return self._impl.convert_batch(file_list, output_dir, conversion_type)

    def get_metrics(self):
        if self._use_optimized:
            return self._impl.get_metrics()
        return {}

    def get_stats(self):
        if self._use_optimized:
            return self._impl.get_stats()
        return {}

    def cleanup(self):
        if self._use_optimized:
            self._impl.cleanup()


class _LegacyBatchConverter:
    def __init__(self, progress_callback: Optional[Callable[[int, str], None]] = None):
        self.progress_callback = progress_callback
        self._cancel_event = threading.Event()

    def cancel(self):
        self._cancel_event.set()

    def _report_progress(self, percent: int, message: str):
        if self.progress_callback:
            self.progress_callback(percent, message)

    def convert_batch(
        self,
        file_list: List[str],
        output_dir: str,
        conversion_type: str,
    ) -> Tuple[List[str], List[Tuple[str, str]]]:
        successes = []
        failures = []

        total = len(file_list)

        for idx, file_path in enumerate(file_list):
            if self._cancel_event.is_set():
                self._report_progress(
                    int((idx / max(total, 1)) * 100),
                    "转换已取消"
                )
                break

            base_progress = int((idx / max(total, 1)) * 100)

            def file_progress(pct, msg):
                overall = base_progress + int(pct / max(total, 1))
                self._report_progress(min(overall, 100), f"[{idx+1}/{total}] {msg}")

            try:
                if conversion_type == "pdf2word":
                    converter = PDFToWordConverter(progress_callback=file_progress)
                    output_name = Path(file_path).stem + ".docx"
                    output_path = os.path.join(output_dir, output_name)
                    result = converter.convert(file_path, output_path)
                    successes.append(result)
                elif conversion_type == "word2pdf":
                    converter = WordToPDFConverter(progress_callback=file_progress)
                    output_name = Path(file_path).stem + ".pdf"
                    output_path = os.path.join(output_dir, output_name)
                    result = converter.convert(file_path, output_path)
                    successes.append(result)
                else:
                    failures.append((file_path, f"不支持的转换类型: {conversion_type}"))
            except ConversionError as e:
                failures.append((file_path, str(e)))
            except Exception as e:
                logger.error(f"批量转换异常: {traceback.format_exc()}")
                failures.append((file_path, f"未知错误: {str(e)}"))

        self._report_progress(100, f"批量转换完成: 成功 {len(successes)} / 失败 {len(failures)}")
        return successes, failures
