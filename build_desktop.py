"""Build a self-contained Windows desktop folder with the current Python runtime."""
from __future__ import annotations

import importlib.util
import os
import shutil
import subprocess
import sys
import sysconfig
from pathlib import Path


ROOT = Path(__file__).resolve().parent
LAUNCHER = r"""
using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;

static class Launcher {
    [STAThread]
    static void Main() {
        try {
            string root = AppDomain.CurrentDomain.BaseDirectory;
            string program = Path.Combine(root, "app", "desktop.py");
            var start = new ProcessStartInfo(Path.Combine(root, "runtime", "pythonw.exe"),
                "\"" + program + "\"");
            start.UseShellExecute = false;
            start.WorkingDirectory = Path.GetDirectoryName(program);
            start.EnvironmentVariables["ELECTRICAL_STUDIO_PORTABLE"] = "1";
            Process.Start(start);
        } catch (Exception ex) {
            MessageBox.Show(ex.Message, "Electrical Design Studio", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
"""


def make_output():
    dist = ROOT / "dist"
    dist.mkdir(exist_ok=True)
    build = dist / "ElectricalDesignStudio"
    counter = 2
    while build.exists():
        build = dist / f"ElectricalDesignStudio-{counter}"
        counter += 1
    build.mkdir()
    return build


def build():
    if sys.platform != "win32" or sys.prefix == sys.base_prefix:
        raise RuntimeError("Chạy lệnh build bằng Python trong .venv-dev trên Windows.")
    dependencies = ("mcp", "openpyxl", "pythoncom", "webview", "win32com")
    missing = [module for module in dependencies if importlib.util.find_spec(module) is None]
    if missing:
        raise RuntimeError(f"Thiếu thư viện trong môi trường build: {', '.join(missing)}")
    framework = Path(os.environ["WINDIR"]) / "Microsoft.NET"
    compilers = [framework / flavor / "v4.0.30319" / "csc.exe" for flavor in ("Framework64", "Framework")]
    compiler = next((item for item in compilers if item.is_file()), None)
    if compiler is None:
        raise FileNotFoundError("Thiếu trình biên dịch .NET Framework (csc.exe).")

    subprocess.run(["node", "build.mjs"], cwd=ROOT / "ui", check=True)
    target = make_output()
    runtime = target / "runtime"
    runtime.mkdir()
    app = target / "app"
    app.mkdir()
    base = Path(sys.base_prefix)
    version = f"{sys.version_info.major}{sys.version_info.minor}"
    for filename in ("python.exe", "pythonw.exe", f"python{version}.dll", "python3.dll", "LICENSE.txt"):
        shutil.copy2(base / filename, runtime)
    for dll in base.glob("vcruntime*.dll"):
        shutil.copy2(dll, runtime)
    stdlib_ignore = shutil.ignore_patterns("site-packages", "__pycache__", "test", "tests", "ensurepip")
    shutil.copytree(base / "Lib", runtime / "Lib", ignore=stdlib_ignore)
    shutil.copytree(base / "DLLs", runtime / "DLLs")
    packages = Path(sysconfig.get_path("purelib"))
    bundled_packages = runtime / "Lib" / "site-packages"
    shutil.copytree(packages, bundled_packages, ignore=shutil.ignore_patterns("__pycache__", "pip", "_pytest", "pytest"))
    for dll in (packages / "pywin32_system32").glob("*.dll"):
        shutil.copy2(dll, runtime)
    (runtime / f"python{version}._pth").write_text(
        ".\nDLLs\nLib\nLib/site-packages\nLib/site-packages/win32\nLib/site-packages/win32/lib\nimport site\n",
        encoding="ascii",
    )

    shutil.copy2(ROOT / "desktop.py", app)
    shutil.copytree(ROOT / "src", app / "src", ignore=shutil.ignore_patterns("__pycache__"))
    lisp_src = ROOT / "VeSoDoDonTuyen_UI.lsp" if (ROOT / "VeSoDoDonTuyen_UI.lsp").is_file() else ROOT.parent / "VeSoDoDonTuyen_UI.lsp"
    shutil.copy2(lisp_src, target)
    smoke_test = ("import sys; sys.path.insert(0, 'src'); "
                  "import webview, pythoncom, openpyxl; "
                  "from excel_mcp import design_workbook, mcp_server; "
                  "assert design_workbook.sample_design()['cabinets']; "
                  "assert mcp_server.get_studio_html().startswith('<!doctype html>')")
    subprocess.run([runtime / "python.exe", "-B", "-c", smoke_test], cwd=app, check=True)

    launcher_source = app / "launcher.cs"
    launcher_source.write_text(LAUNCHER, encoding="utf-8-sig")
    executable = target / "ElectricalDesignStudio.exe"
    icon_file = ROOT / "src" / "excel_mcp" / "assets" / "app.ico"
    csc_args = [
        compiler, "/nologo", "/target:winexe", "/reference:System.Windows.Forms.dll",
        f"/out:{executable}",
    ]
    if icon_file.is_file():
        csc_args.append(f"/win32icon:{icon_file}")
    csc_args.append(launcher_source)
    try:
        subprocess.run(csc_args, check=True)
    finally:
        launcher_source.unlink()
    print(executable)


if __name__ == "__main__":
    build()
