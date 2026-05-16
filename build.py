import os
import sys
import subprocess
import shutil
from pathlib import Path


def clean_build():
    dirs_to_clean = ["build", "dist", "__pycache__"]
    for d in dirs_to_clean:
        if os.path.exists(d):
            try:
                shutil.rmtree(d)
            except PermissionError:
                print(f"[WARN] 无法删除 {d}，请手动清理")
    for spec in Path(".").glob("*.spec"):
        try:
            spec.unlink()
        except PermissionError:
            print(f"[WARN] 无法删除 {spec}，请手动清理")
    print("[OK] 清理完成")


def run_pyinstaller():
    print("=" * 60)
    print("  开始打包 PDF<->Word 格式转换工具")
    print("=" * 60)

    app_name = "PDF_Word_Converter"

    exclude_modules = [
        "tensorflow", "keras", "torch", "torchvision",
        "ultralytics", "transformers", "tokenizers",
        "sympy", "mpmath",
        "IPython", "ipykernel", "jupyter", "jupyterlab",
        "nbformat", "nbconvert", "notebook",
        "matplotlib", "seaborn", "plotly",
        "pandas", "sqlalchemy", "sqlite3",
        "PIL", "Pillow",
        "scipy", "scikit-learn", "sklearn",
        "h5py", "tables",
        "rich", "prompt_toolkit",
        "numba", "llvmlite",
        "zmq", "tornado",
        "cryptography", "bcrypt", "paramiko",
        "networkx", "yaml", "ruamel",
        "urllib3", "requests",
        "aiohttp", "websockets",
        "grpc", "protobuf",
        "openpyxl", "xlrd", "xlsxwriter",
        "psutil", "watchdog",
        "pytest", "coverage", "hypothesis",
        "sphinx", "docutils",
        "conda", "anaconda",
    ]

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--name", app_name,
        "--onefile",
        "--windowed",
        "--clean",
        "--noconfirm",
        "--add-data", f"gui.py{os.pathsep}.",
        "--add-data", f"converter.py{os.pathsep}.",
        "--add-data", f"resource_monitor.py{os.pathsep}.",
        "--add-data", f"memory_optimizer.py{os.pathsep}.",
        "--add-data", f"task_scheduler.py{os.pathsep}.",
        "--add-data", f"cache_manager.py{os.pathsep}.",
        "--hidden-import", "pdf2docx",
        "--hidden-import", "docx2pdf",
        "--hidden-import", "pythoncom",
        "--hidden-import", "win32com",
        "--hidden-import", "win32com.client",
        "--hidden-import", "PyPDF2",
        "--hidden-import", "reportlab",
        "--hidden-import", "reportlab.lib.pagesizes",
        "--hidden-import", "reportlab.lib.styles",
        "--hidden-import", "reportlab.platypus",
        "--hidden-import", "reportlab.lib.units",
        "--hidden-import", "reportlab.lib.enums",
        "--hidden-import", "docx",
        "--hidden-import", "psutil",
        "--collect-all", "pdf2docx",
        "--collect-all", "docx2pdf",
        "main.py",
    ]

    for mod in exclude_modules:
        cmd.extend(["--exclude-module", mod])

    print(f"\n[INFO] 执行 PyInstaller 打包...\n")

    result = subprocess.run(cmd, cwd=os.path.dirname(os.path.abspath(__file__)))

    if result.returncode == 0:
        exe_path = os.path.join("dist", f"{app_name}.exe")
        if os.path.exists(exe_path):
            size_mb = os.path.getsize(exe_path) / (1024 * 1024)
            print(f"\n" + "=" * 60)
            print(f"  OK 打包成功!")
            print(f"  文件: {os.path.abspath(exe_path)}")
            print(f"  大小: {size_mb:.1f} MB")
            print(f"=" * 60)
        else:
            print("[ERROR] exe 文件未生成，请检查上方错误日志")
            return 1
    else:
        print(f"\n[ERROR] 打包失败, 返回码: {result.returncode}")
        return result.returncode

    return 0


def main():
    clean_build()
    return run_pyinstaller()


if __name__ == "__main__":
    sys.exit(main())
