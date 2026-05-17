import os
import sys
import subprocess
import shutil
from pathlib import Path


def clean_build():
    for d in ["build", "dist", "__pycache__"]:
        if os.path.exists(d):
            try:
                shutil.rmtree(d)
            except PermissionError:
                print(f"[WARN] cannot delete {d}")
    for spec in Path(".").glob("*.spec"):
        try:
            spec.unlink()
        except PermissionError:
            print(f"[WARN] cannot delete {spec}")
    print("[OK] cleanup done")


def get_upx_path():
    candidates = [
        shutil.which("upx"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "upx", "upx-4.2.4-win64", "upx.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "upx", "upx-4.2.3-win64", "upx.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "upx", "upx.exe"),
        os.path.join(os.path.dirname(sys.executable), "Scripts", "upx.exe"),
        os.path.join(os.environ.get("PROGRAMFILES", ""), "upx", "upx.exe"),
    ]
    for p in candidates:
        if p and os.path.isfile(p):
            return p
    return None


def run_pyinstaller():
    print("=" * 60)
    print("  Packaging PDF<->Word Converter (optimized)")
    print("=" * 60)

    app_name = "PDF_Word_Converter"

    builtin_modules = [
        "pydoc", "doctest", "unittest", "test",
        "this", "antigravity",
    ]
    heavy_excludes = [
        "tensorflow", "keras", "torch", "torchvision", "ultralytics",
        "transformers", "tokenizers", "sympy", "mpmath",
        "IPython", "ipykernel", "jupyter", "jupyterlab",
        "nbformat", "nbconvert", "notebook", "matplotlib", "seaborn",
        "plotly", "pandas", "sqlalchemy", "sqlite3",
        "PIL", "Pillow", "scipy", "scikit-learn", "sklearn",
        "h5py", "tables", "rich", "prompt_toolkit",
        "numba", "llvmlite", "zmq", "tornado",
        "cryptography", "bcrypt", "paramiko",
        "networkx", "yaml", "ruamel",
        "urllib3", "requests", "aiohttp", "websockets",
        "grpc", "protobuf", "openpyxl", "xlrd", "xlsxwriter",
        "psutil", "watchdog",
        "pytest", "coverage", "hypothesis",
        "sphinx", "docutils", "conda", "anaconda",
        "numpy", "numpy.core", "numpy.lib", "numpy.linalg",
        "lxml", "lxml.etree", "lxml.objectify",
        "distutils", "setuptools", "pkg_resources",
        "multiprocessing", "concurrent.futures.process",
        "ctypes", "ctypes.test",
        "bdb", "curses", "ensurepip", "idlelib",
        "turtle", "turtledemo", "venv",
        "wsgiref", "socketserver", "smtpd",
    ]

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--name", app_name,
        "--onefile",
        "--windowed",
        "--clean",
        "--noconfirm",
        "--strip",
        "--optimize", "2",
    ]

    upx_path = get_upx_path()
    if upx_path:
        cmd.extend(["--upx-dir", os.path.dirname(upx_path)])
        print(f"\n[INFO] UPX found: {upx_path}")
    else:
        print("\n[INFO] UPX not found, skipping UPX compression")
        print("       install via: pip install upx  or download from https://upx.github.io")

    cmd.extend([
        "--add-data", f"gui.py{os.pathsep}.",
        "--add-data", f"converter.py{os.pathsep}.",
        "--add-data", f"resource_monitor.py{os.pathsep}.",
        "--add-data", f"memory_optimizer.py{os.pathsep}.",
        "--add-data", f"task_scheduler.py{os.pathsep}.",
        "--add-data", f"cache_manager.py{os.pathsep}.",
    ])

    hidden_imports = [
        "pdf2docx", "pdf2docx.converter",
        "docx2pdf",
        "pythoncom", "win32com", "win32com.client",
        "PyPDF2", "PyPDF2.generic", "PyPDF2.reader", "PyPDF2.writer",
        "reportlab", "reportlab.lib.pagesizes",
        "reportlab.lib.styles", "reportlab.platypus",
        "reportlab.lib.units", "reportlab.lib.enums",
        "reportlab.pdfbase", "reportlab.pdfbase.ttfonts",
        "reportlab.pdfbase.pdfmetrics",
        "reportlab.pdfgen", "reportlab.pdfgen.canvas",
        "docx", "docx.document", "docx.shared",
        "docx.text", "docx.table", "docx.styles",
    ]
    for mod in hidden_imports:
        cmd.extend(["--hidden-import", mod])

    all_excludes = builtin_modules + heavy_excludes
    for mod in all_excludes:
        cmd.extend(["--exclude-module", mod])

    cmd.append("main.py")

    print(f"\n[INFO] Running PyInstaller...\n")

    result = subprocess.run(cmd, cwd=os.path.dirname(os.path.abspath(__file__)))

    if result.returncode == 0:
        exe_path = os.path.join("dist", f"{app_name}.exe")
        if os.path.exists(exe_path):
            size_mb = os.path.getsize(exe_path) / (1024 * 1024)
            print(f"\n" + "=" * 60)
            print(f"  OK  package success!")
            print(f"  File: {os.path.abspath(exe_path)}")
            print(f"  Size: {size_mb:.1f} MB")
            print(f"=" * 60)
        else:
            print("[ERROR] exe not generated")
            return 1
    else:
        print(f"\n[ERROR] package failed, rc={result.returncode}")
        return result.returncode

    return 0


def main():
    clean_build()
    return run_pyinstaller()


if __name__ == "__main__":
    sys.exit(main())
