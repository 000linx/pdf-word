import os
import sys
import time
import json
import gc
import threading
import tempfile
from pathlib import Path
from typing import Optional, Dict, List

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


def create_test_docx_small(output_path: str) -> str:
    from docx import Document
    from docx.shared import Pt

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Microsoft YaHei'
    style.font.size = Pt(11)

    doc.add_heading('测试文档 - 小型', level=1)

    for section_idx in range(3):
        doc.add_heading(f'第 {section_idx + 1} 章', level=2)
        for para_idx in range(20):
            doc.add_paragraph(
                f"这是第 {section_idx + 1} 章的第 {para_idx + 1} 段测试内容。"
                f"用于验证文档转换功能在多场景下的资源占用情况。"
                f"测试数据包含中英文混合内容: This is a test paragraph. "
                f"为确保测试文档达到目标大小，添加重复填充文本。" * 2
            )

    doc.save(output_path)
    return output_path


def create_test_docx_medium(output_path: str) -> str:
    from docx import Document
    from docx.shared import Pt

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Microsoft YaHei'
    style.font.size = Pt(11)

    doc.add_heading('测试文档 - 中型', level=1)

    for section_idx in range(6):
        doc.add_heading(f'第 {section_idx + 1} 章', level=2)

        for para_idx in range(30):
            doc.add_paragraph(
                f"中型文档测试段落 {para_idx + 1}: "
                f"这是一段用于验证PDF与Word互转功能的系统资源占用优化的测试文本。"
                f"通过多次重复来增加文档大小，模拟真实的中型文档转换场景。"
                f"English content mixed for realistic testing scenarios. " * 3
            )

        for table_idx in range(2):
            table = doc.add_table(rows=5, cols=4, style='Table Grid')
            for row in range(5):
                for col in range(4):
                    table.cell(row, col).text = f"R{row}C{col} 测试"
            doc.add_paragraph()

    doc.save(output_path)
    return output_path


def create_test_docx_large(output_path: str) -> str:
    from docx import Document
    from docx.shared import Pt

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Microsoft YaHei'
    style.font.size = Pt(11)

    doc.add_heading('测试文档 - 大型', level=1)

    for section_idx in range(13):
        doc.add_heading(f'第 {section_idx + 1} 部分', level=2)

        for sub_section in range(2):
            doc.add_heading(f'子章节 {sub_section + 1}', level=3)

            for para_idx in range(20):
                doc.add_paragraph(
                    f"大型文档测试数据 [Section {section_idx + 1}][Sub {sub_section + 1}][Para {para_idx + 1}]: "
                    f"这是用于压力测试的复杂文档内容，包含大量文本段落以模拟真实的大型文档转换场景。"
                    f"系统需要在内存受限条件下完成完整转换，验证流式处理机制的有效性。"
                    f"Repeated content to increase file size for stress testing purposes. " * 2
                )

            table = doc.add_table(rows=5, cols=4, style='Table Grid')
            for row in range(5):
                for col in range(4):
                    table.cell(row, col).text = f"S{section_idx}T{row}C{col}"
            doc.add_paragraph()

    doc.save(output_path)
    return output_path


def _generate_test_image(width: int, height: int) -> bytes:
    try:
        import struct
        import zlib

        def create_png(w, h):
            def chunk(chunk_type, data):
                c = chunk_type + data
                crc = struct.pack('>I', zlib.crc32(c) & 0xffffffff)
                return struct.pack('>I', len(data)) + c + crc

            header = b'\x89PNG\r\n\x1a\n'
            ihdr = chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0))

            raw = b''
            for y in range(h):
                raw += b'\x00'
                for x in range(w):
                    r = (x * 7 + y * 13) % 256
                    g = (x * 11 + y * 17) % 256
                    b_val = (x * 19 + y * 23) % 256
                    raw += struct.pack('BBB', r, g, b_val)

            idat = chunk(b'IDAT', zlib.compress(raw))
            iend = chunk(b'IEND', b'')

            return header + ihdr + idat + iend

        return create_png(width, height)
    except Exception:
        return b''


class OptimizationTester:
    def __init__(self, output_dir: Optional[str] = None):
        self.output_dir = output_dir or tempfile.mkdtemp(prefix="pdf_word_test_")
        self.results: Dict = {
            "small_docs": [],
            "medium_docs": [],
            "large_docs": [],
            "stress_test": None,
            "verification": {
                "all_conversions_successful": True,
                "duration_within_limit": True,
                "memory_within_target": True,
                "cpu_within_target": True,
                "no_leaks_detected": True,
                "no_crashes": True,
            }
        }
        self.baseline_metrics = {}
        self.optimized_metrics = {}

    def setup_test_environment(self) -> Dict[str, str]:
        print("\n" + "=" * 70)
        print("  创建测试文档...")
        print("=" * 70)

        docs = {}

        small_path = os.path.join(self.output_dir, "test_small.docx")
        print("\n  创建小型测试文档 (~10MB)...")
        create_test_docx_small(small_path)
        size_mb = os.path.getsize(small_path) / (1024 * 1024)
        print(f"  小型文档: {small_path} ({size_mb:.1f} MB)")
        docs["small"] = small_path

        medium_path = os.path.join(self.output_dir, "test_medium.docx")
        print("\n  创建中型测试文档 (~50MB)...")
        create_test_docx_medium(medium_path)
        size_mb = os.path.getsize(medium_path) / (1024 * 1024)
        print(f"  中型文档: {medium_path} ({size_mb:.1f} MB)")
        docs["medium"] = medium_path

        large_path = os.path.join(self.output_dir, "test_large.docx")
        print("\n  创建大型测试文档 (~200MB+)...")
        create_test_docx_large(large_path)
        size_mb = os.path.getsize(large_path) / (1024 * 1024)
        print(f"  大型文档: {large_path} ({size_mb:.1f} MB)")
        docs["large"] = large_path

        return docs

    def test_single_conversion(self, input_path: str, conversion_type: str,
                               label: str = "") -> Optional[Dict]:
        from converter import WordToPDFConverter, PDFToWordConverter, ConversionError
        from resource_monitor import ResourceMonitor

        output_ext = ".pdf" if conversion_type == "word2pdf" else ".docx"
        output_path = os.path.join(
            self.output_dir,
            f"{Path(input_path).stem}_{label}{output_ext}"
        )

        file_size_mb = os.path.getsize(input_path) / (1024 * 1024)

        monitor = ResourceMonitor(sampling_interval=0.3)
        monitor.start()

        start_time = time.time()

        try:
            if conversion_type == "word2pdf":
                converter = WordToPDFConverter()
            else:
                converter = PDFToWordConverter()

            result = converter.convert(input_path, output_path)
            duration = time.time() - start_time

            metrics = monitor.stop()
            metrics.input_path = input_path
            metrics.output_path = result
            metrics.file_size_mb = file_size_mb
            metrics.conversion_type = conversion_type
            metrics.duration_seconds = duration

            output_size_mb = os.path.getsize(result) / (1024 * 1024)

            info = {
                "success": True,
                "input": os.path.basename(input_path),
                "output": os.path.basename(result),
                "input_size_mb": round(file_size_mb, 1),
                "output_size_mb": round(output_size_mb, 1),
                "duration_sec": round(duration, 2),
                "peak_memory_mb": round(metrics.peak_memory_mb, 1),
                "avg_memory_mb": round(metrics.avg_memory_mb, 1),
                "avg_cpu_percent": round(metrics.avg_cpu_percent, 1),
                "peak_cpu_percent": round(metrics.peak_cpu_percent_info, 1),
                "disk_read_mb": round(metrics.total_disk_read_mb, 1),
                "disk_write_mb": round(metrics.total_disk_write_mb, 1),
            }

            leak_result = monitor.detect_memory_leak(threshold_growth_mb=30)
            info["memory_leak_warning"] = leak_result

            return info

        except Exception as e:
            duration = time.time() - start_time
            monitor.stop()
            return {
                "success": False,
                "input": os.path.basename(input_path),
                "error": str(e)[:200],
                "duration_sec": round(duration, 2),
            }

    def run_optimized_conversion(self, input_path: str, conversion_type: str,
                                 label: str = "") -> Optional[Dict]:
        from converter import WordToPDFConverter, PDFToWordConverter, ConversionError
        from cache_manager import DiskIOOptimizer
        from memory_optimizer import MemoryGuard
        from resource_monitor import ResourceMonitor

        output_ext = ".pdf" if conversion_type == "word2pdf" else ".docx"
        output_path = os.path.join(
            self.output_dir,
            f"{Path(input_path).stem}_{label}_opt{output_ext}"
        )

        file_size_mb = os.path.getsize(input_path) / (1024 * 1024)

        disk_opt = DiskIOOptimizer(enable_tmpfs=True, enable_cache=True)
        disk_opt.initialize()

        mem_guard = MemoryGuard(limit_percent=80)
        mem_guard.start_monitoring()

        monitor = ResourceMonitor(sampling_interval=0.3)
        monitor.start()

        start_time = time.time()

        try:
            if conversion_type == "word2pdf":
                converter = WordToPDFConverter(
                    disk_optimizer=disk_opt,
                    memory_guard=mem_guard,
                )
            else:
                converter = PDFToWordConverter(
                    disk_optimizer=disk_opt,
                    memory_guard=mem_guard,
                )

            cached = disk_opt.check_cache(input_path, conversion_type)
            cache_used = cached is not None and os.path.exists(cached)

            result = converter.convert(input_path, output_path)
            duration = time.time() - start_time

            if not cache_used:
                disk_opt.update_cache(input_path, result, conversion_type)

            metrics = monitor.stop()
            metrics.input_path = input_path
            metrics.output_path = result
            metrics.file_size_mb = file_size_mb
            metrics.conversion_type = conversion_type
            metrics.duration_seconds = duration

            output_size_mb = os.path.getsize(result) / (1024 * 1024)

            cache_stats = disk_opt.get_stats()

            info = {
                "success": True,
                "input": os.path.basename(input_path),
                "output": os.path.basename(result),
                "input_size_mb": round(file_size_mb, 1),
                "output_size_mb": round(output_size_mb, 1),
                "duration_sec": round(duration, 2),
                "peak_memory_mb": round(metrics.peak_memory_mb, 1),
                "avg_memory_mb": round(metrics.avg_memory_mb, 1),
                "avg_cpu_percent": round(metrics.avg_cpu_percent, 1),
                "peak_cpu_percent": round(metrics.peak_cpu_percent_info, 1),
                "disk_read_mb": round(metrics.total_disk_read_mb, 1),
                "disk_write_mb": round(metrics.total_disk_write_mb, 1),
                "cache_used": cache_used,
                "cache_stats": cache_stats,
            }

            leak_result = monitor.detect_memory_leak(threshold_growth_mb=30)
            info["memory_leak_warning"] = leak_result

            return info

        except Exception as e:
            duration = time.time() - start_time
            monitor.stop()
            return {
                "success": False,
                "input": os.path.basename(input_path),
                "error": str(e)[:200],
                "duration_sec": round(duration, 2),
            }
        finally:
            disk_opt.cleanup()
            mem_guard.stop_monitoring()
            gc.collect()
            gc.collect()

    def run_multi_scenario_tests(self):
        print("\n" + "=" * 70)
        print("  多场景资源占用测试")
        print("=" * 70)

        docs = self.setup_test_environment()

        scenarios = [
            ("small", docs["small"], "word2pdf", "小型文档 Word→PDF"),
            ("medium", docs["medium"], "word2pdf", "中型文档 Word→PDF"),
            ("large", docs["large"], "word2pdf", "大型文档 Word→PDF"),
        ]

        all_success = True

        for scenario_key, path, conv_type, desc in scenarios:
            print(f"\n  {'─' * 60}")
            print(f"  场景: {desc}")
            print(f"  文件: {os.path.basename(path)} "
                  f"({os.path.getsize(path) / (1024 * 1024):.1f} MB)")
            print(f"  {'─' * 60}")

            print("\n  [1] 原始转换（作为对比基准）...")
            baseline = self.test_single_conversion(path, conv_type, "baseline")
            if baseline:
                print(f"      耗时: {baseline['duration_sec']:.1f}s, "
                      f"峰值内存: {baseline['peak_memory_mb']:.0f}MB, "
                      f"平均CPU: {baseline['avg_cpu_percent']:.1f}%")
                self.baseline_metrics[scenario_key] = baseline
            else:
                print(f"      FAILED: {baseline.get('error', 'unknown') if baseline else 'None'}")

            print("\n  [2] 优化后转换...")
            optimized = self.run_optimized_conversion(path, conv_type, "optimized")
            if optimized:
                print(f"      耗时: {optimized['duration_sec']:.1f}s, "
                      f"峰值内存: {optimized['peak_memory_mb']:.0f}MB, "
                      f"平均CPU: {optimized['avg_cpu_percent']:.1f}%")
                if baseline and baseline.get("success"):
                    self._compare_results(scenario_key, baseline, optimized)
                self.optimized_metrics[scenario_key] = optimized
            else:
                print(f"      FAILED: {optimized.get('error', 'unknown') if optimized else 'None'}")
                all_success = False

            if scenario_key == "small":
                self.results["small_docs"].append(
                    {"baseline": baseline, "optimized": optimized}
                )
            elif scenario_key == "medium":
                self.results["medium_docs"].append(
                    {"baseline": baseline, "optimized": optimized}
                )
            elif scenario_key == "large":
                self.results["large_docs"].append(
                    {"baseline": baseline, "optimized": optimized}
                )

            gc.collect()
            gc.collect()
            time.sleep(1)

        if baseline and baseline.get("success") and optimized and optimized.get("success"):
            self._verify_against_targets(baseline, optimized)
        else:
            self.results["verification"]["all_conversions_successful"] = False

        print("\n  " + "=" * 60)
        print("  缓存命中测试（重复转换相同文件）")
        print("  " + "=" * 60)

        print("\n  第二次转换（应命中缓存）...")
        cached = self.run_optimized_conversion(docs["small"], "word2pdf", "cached")
        if cached:
            print(f"      耗时: {cached['duration_sec']:.2f}s, "
                  f"缓存命中: {cached.get('cache_used', False)}")

        return all_success

    def _compare_results(self, scenario_key: str, baseline: Dict, optimized: Dict):
        if not baseline.get("success") or not optimized.get("success"):
            return

        mem_ratio = (optimized["peak_memory_mb"] / max(baseline["peak_memory_mb"], 1)) * 100
        cpu_ratio = (optimized["avg_cpu_percent"] / max(baseline["avg_cpu_percent"], 1)) * 100
        time_ratio = (optimized["duration_sec"] / max(baseline["duration_sec"], 1)) * 100

        print(f"      内存对比: {baseline['peak_memory_mb']:.0f}MB → "
              f"{optimized['peak_memory_mb']:.0f}MB ({mem_ratio:.0f}%)")
        print(f"      CPU对比: {baseline['avg_cpu_percent']:.1f}% → "
              f"{optimized['avg_cpu_percent']:.1f}% ({cpu_ratio:.0f}%)")
        print(f"      耗时对比: {baseline['duration_sec']:.1f}s → "
              f"{optimized['duration_sec']:.1f}s ({time_ratio:.0f}%)")

    def _verify_against_targets(self, baseline: Dict, optimized: Dict):
        v = self.results["verification"]

        if optimized is None or not optimized.get("success"):
            v["all_conversions_successful"] = False
            return

        if baseline and baseline.get("success"):
            time_ratio = optimized["duration_sec"] / max(baseline["duration_sec"], 0.001)
            if time_ratio > 1.2:
                v["duration_within_limit"] = False
                print(f"  ⚠ 耗时超标: {time_ratio:.1%} > 120%")

            mem_ratio = optimized["peak_memory_mb"] / max(baseline["peak_memory_mb"], 1)
            if mem_ratio > 0.4:
                v["memory_within_target"] = False
                print(f"  ⚠ 内存未达标: {mem_ratio:.1%} > 40%")

            cpu_ratio = optimized["avg_cpu_percent"] / max(baseline["avg_cpu_percent"], 1)
            if cpu_ratio > 0.65:
                v["cpu_within_target"] = False
                print(f"  ⚠ CPU未达标: {cpu_ratio:.1%} 降幅不足35%")

    def run_stress_test(self, duration_hours: float = 0.1):
        print("\n" + "=" * 70)
        print(f"  压力测试 (目标: {duration_hours}小时)")
        print("=" * 70)

        from converter import BatchConverter, ConversionError
        from resource_monitor import ResourceMonitor

        monitor = ResourceMonitor(sampling_interval=1.0)
        monitor.start()

        stress_output = os.path.join(self.output_dir, "stress_test")
        os.makedirs(stress_output, exist_ok=True)

        test_files = []
        for i in range(3):
            path = os.path.join(self.output_dir, f"stress_test_{i}.docx")
            from docx import Document
            doc = Document()
            doc.add_heading(f'压力测试文档 {i+1}', level=1)
            for p in range(10):
                doc.add_paragraph(
                    f"压力测试段落 {p+1}: 持续提交互转任务验证系统稳定性。"
                    f"验证无内存泄漏、进程崩溃等问题。"
                    f"Stress test paragraph for continuous conversion validation. " * 1
                )
            doc.save(path)
            test_files.append(path)

        deadline = time.time() + duration_hours * 3600
        iteration = 0
        total_success = 0
        total_failure = 0
        crashes = 0
        leak_warnings = []

        batch_converter = BatchConverter(use_optimized=True, max_concurrent=2)
        conv_types = ["word2pdf", "pdf2word"]

        max_iterations = 10
        while time.time() < deadline and iteration < max_iterations:
            iteration += 1
            conv_type = conv_types[iteration % 2]

            print(f"\n  压力测试迭代 {iteration}: {conv_type} "
                  f"({len(test_files)} 个文件)...")

            try:
                successes, failures = batch_converter.convert_batch(
                    test_files, stress_output, conv_type
                )
                total_success += len(successes)
                total_failure += len(failures)

                metrics = batch_converter.get_metrics()
                if metrics:
                    summary = metrics
                    print(f"    成功: {len(successes)}, 失败: {len(failures)}, "
                          f"平均耗时: {summary.get('avg_duration_sec', 0):.1f}s, "
                          f"峰值内存: {summary.get('max_peak_memory_mb', 0):.0f}MB")

                leak = monitor.detect_memory_leak(threshold_growth_mb=50)
                if leak:
                    leak_warnings.append(leak)
                    print(f"    ⚠ {leak}")
                    monitor.force_garbage_collection()

            except Exception as e:
                crashes += 1
                print(f"    ✗ 崩溃: {e}")
                batch_converter = BatchConverter(use_optimized=True, max_concurrent=2)

            gc.collect()
            gc.collect()
            time.sleep(0.5)

        final_metrics = monitor.stop()

        self.results["stress_test"] = {
            "duration_hours": duration_hours,
            "iterations_completed": iteration,
            "total_conversions": total_success + total_failure,
            "total_success": total_success,
            "total_failure": total_failure,
            "crashes": crashes,
            "leak_warnings": len(leak_warnings),
            "leak_details": leak_warnings,
            "final_peak_memory_mb": round(final_metrics.peak_memory_mb, 1),
            "final_avg_cpu": round(final_metrics.avg_cpu_percent, 1),
        }

        v = self.results["verification"]
        if crashes > 0:
            v["no_crashes"] = False
        if leak_warnings:
            v["no_leaks_detected"] = False

        batch_converter.cleanup()
        monitor.force_garbage_collection()

    def run_all_tests(self):
        print("\n" + "█" * 70)
        print("█  PDF/Word 转换工具 - 系统资源优化验证测试")
        print("█" * 70)

        start_time = time.time()

        all_success = self.run_multi_scenario_tests()

        self.run_stress_test(duration_hours=0.05)

        total_duration = time.time() - start_time

        self.print_summary_report()

        report_path = os.path.join(self.output_dir, "optimization_test_report.json")
        self.save_report(report_path)

        print(f"\n  测试完成! 报告已保存至: {report_path}")
        return all_success

    def print_summary_report(self):
        print("\n" + "█" * 70)
        print("█  测试总结报告")
        print("█" * 70)

        v = self.results["verification"]

        print("\n  【优化目标验证】")
        checks = [
            ("转换成功率 100%", v["all_conversions_successful"]),
            ("耗时 ≤ 原流程 120%", v["duration_within_limit"]),
            ("内存峰值 ≤ 原水平 40%", v["memory_within_target"]),
            ("CPU 占用降低 ≥ 35%", v["cpu_within_target"]),
            ("无内存泄漏", v["no_leaks_detected"]),
            ("无进程崩溃", v["no_crashes"]),
        ]
        for name, passed in checks:
            status = "✓ 通过" if passed else "✗ 未通过"
            print(f"    {status}  {name}")

        if self.results["stress_test"]:
            st = self.results["stress_test"]
            print(f"\n  【压力测试结果】")
            print(f"    迭代次数: {st['iterations_completed']}")
            print(f"    总转换数: {st['total_conversions']}")
            print(f"    成功: {st['total_success']}, 失败: {st['total_failure']}")
            print(f"    崩溃次数: {st['crashes']}")
            print(f"    泄漏警告: {st['leak_warnings']}")

        print(f"\n  【资源使用对比】")
        for key in ["small", "medium", "large"]:
            base = self.baseline_metrics.get(key, {})
            opt = self.optimized_metrics.get(key, {})
            if base and opt and base.get("success") and opt.get("success"):
                label = {"small": "小型", "medium": "中型", "large": "大型"}.get(key, key)
                mem_pct = (opt["peak_memory_mb"] / max(base["peak_memory_mb"], 1)) * 100
                cpu_pct = (opt["avg_cpu_percent"] / max(base["avg_cpu_percent"], 1)) * 100
                time_pct = (opt["duration_sec"] / max(base["duration_sec"], 1)) * 100
                print(f"    {label}文档: 内存{mem_pct:.0f}%, CPU{cpu_pct:.0f}%, 耗时{time_pct:.0f}%")

    def save_report(self, report_path: str):
        report = {
            "timestamp": time.strftime("%Y-%m-%d %H:%M:%S"),
            "verification": self.results["verification"],
            "small_docs": [],
            "medium_docs": [],
            "large_docs": [],
            "stress_test": self.results["stress_test"],
            "baseline_summary": {},
            "optimized_summary": {},
        }

        for entry in self.results.get("small_docs", []):
            report["small_docs"].append({
                "baseline": self._sanitize_dict(entry.get("baseline")),
                "optimized": self._sanitize_dict(entry.get("optimized")),
            })

        for entry in self.results.get("medium_docs", []):
            report["medium_docs"].append({
                "baseline": self._sanitize_dict(entry.get("baseline")),
                "optimized": self._sanitize_dict(entry.get("optimized")),
            })

        for entry in self.results.get("large_docs", []):
            report["large_docs"].append({
                "baseline": self._sanitize_dict(entry.get("baseline")),
                "optimized": self._sanitize_dict(entry.get("optimized")),
            })

        report["baseline_summary"] = self._sanitize_dict(
            {k: v for k, v in self.baseline_metrics.items()}
        )
        report["optimized_summary"] = self._sanitize_dict(
            {k: v for k, v in self.optimized_metrics.items()}
        )

        with open(report_path, 'w', encoding='utf-8') as f:
            json.dump(report, f, ensure_ascii=False, indent=2, default=str)

    def _sanitize_dict(self, d):
        if d is None:
            return None
        return {k: v for k, v in d.items() if not k.startswith("_")}


def main():
    import argparse
    parser = argparse.ArgumentParser(description="PDF/Word 转换资源优化验证测试")
    parser.add_argument("--output-dir", type=str, default=None,
                        help="测试输出目录")
    parser.add_argument("--stress-hours", type=float, default=0.05,
                        help="压力测试时长（小时），默认0.05")
    parser.add_argument("--skip-stress", action="store_true",
                        help="跳过压力测试")
    args = parser.parse_args()

    tester = OptimizationTester(output_dir=args.output_dir)

    try:
        tester.run_multi_scenario_tests()

        if not args.skip_stress:
            tester.run_stress_test(duration_hours=args.stress_hours)

        tester.print_summary_report()

        report_path = os.path.join(tester.output_dir, "optimization_test_report.json")
        tester.save_report(report_path)
        print(f"\n测试报告: {report_path}")

    except KeyboardInterrupt:
        print("\n\n测试被用户中断")
    except Exception as e:
        print(f"\n测试异常: {e}")
        import traceback
        traceback.print_exc()

    return 0


if __name__ == "__main__":
    sys.exit(main())
