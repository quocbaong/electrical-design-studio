"""Build a single-file Windows installer: ElectricalDesignStudio_Setup.exe."""
from __future__ import annotations

import os
import subprocess
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DIST = ROOT / "dist"
def _latest_source_dir() -> Path:
    candidates = [p for p in DIST.glob("ElectricalDesignStudio*") if p.is_dir() and (p / "ElectricalDesignStudio.exe").is_file()]
    if not candidates:
        raise FileNotFoundError(f"Chưa có bản build nào trong {DIST}. Hãy chạy build_desktop.py trước.")
    return max(candidates, key=lambda p: p.stat().st_mtime)


SOURCE_DIR = _latest_source_dir()
OUTPUT_EXE = DIST / "ElectricalDesignStudio_Setup.exe"

INSTALLER_CS = r"""
using Microsoft.Win32;
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;

static class SetupProgram {
    [STAThread]
    static void Main(string[] args) {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        bool silent = args.Length > 0 && args[0].Equals("/S", StringComparison.OrdinalIgnoreCase);
        if (silent) {
            try {
                InstallApp(null);
            } catch (Exception ex) {
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
            return;
        }
        Application.Run(new SetupForm());
    }

    internal static string DefaultInstallDir() {
        string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Path.Combine(local, "Programs", "ElectricalDesignStudio");
    }

    internal static string InstallApp(Action<string> onProgress) {
        string installDir = DefaultInstallDir();
        if (onProgress != null) onProgress("Đang chuẩn bị thư mục cài đặt...");

        // Close any running instance from the same install folder if needed
        if (Directory.Exists(installDir)) {
            try {
                Directory.Delete(installDir, true);
            } catch {
                // If locked files exist, overwrite what we can
            }
        }
        Directory.CreateDirectory(installDir);

        if (onProgress != null) onProgress("Đang giải nén phần mềm Electrical Design Studio...");
        string tempZip = Path.Combine(Path.GetTempPath(), "eds_setup_" + Guid.NewGuid().ToString("N") + ".zip");
        try {
            var asm = Assembly.GetExecutingAssembly();
            using (Stream res = asm.GetManifestResourceStream("payload.zip")) {
                if (res == null) throw new InvalidOperationException("Gói cài đặt bị thiếu dữ liệu.");
                using (FileStream fs = File.Create(tempZip)) {
                    res.CopyTo(fs);
                }
            }
            using (ZipArchive archive = ZipFile.OpenRead(tempZip)) {
                foreach (ZipArchiveEntry entry in archive.Entries) {
                    string fullPath = Path.GetFullPath(Path.Combine(installDir, entry.FullName));
                    if (!fullPath.StartsWith(Path.GetFullPath(installDir), StringComparison.OrdinalIgnoreCase))
                        continue;
                    if (string.IsNullOrEmpty(entry.Name)) {
                        Directory.CreateDirectory(fullPath);
                    } else {
                        Directory.CreateDirectory(Path.GetDirectoryName(fullPath));
                        entry.ExtractToFile(fullPath, true);
                    }
                }
            }
        } finally {
            if (File.Exists(tempZip)) {
                try { File.Delete(tempZip); } catch { }
            }
        }

        string exePath = Path.Combine(installDir, "ElectricalDesignStudio.exe");
        if (!File.Exists(exePath)) {
            throw new FileNotFoundException("Không tìm thấy file chương trình sau khi giải nén.", exePath);
        }

        if (onProgress != null) onProgress("Đang tạo biểu tượng trên Desktop và Start Menu...");
        CreateShortcut(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Electrical Design Studio.lnk"),
            exePath, installDir
        );
        string startMenuDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.StartMenu),
            "Programs", "Electrical Design Studio"
        );
        Directory.CreateDirectory(startMenuDir);
        CreateShortcut(Path.Combine(startMenuDir, "Electrical Design Studio.lnk"), exePath, installDir);
        string uninstallExe = Path.Combine(installDir, "Uninstall.exe");
        if (File.Exists(uninstallExe)) {
            CreateShortcut(Path.Combine(startMenuDir, "Uninstall Electrical Design Studio.lnk"), uninstallExe, installDir);
        }

        if (onProgress != null) onProgress("Đang đăng ký phần mềm vào Windows Installed Apps...");
        RegisterUninstallEntry(installDir, exePath, uninstallExe);

        return exePath;
    }

    private static void RegisterUninstallEntry(string installDir, string exePath, string uninstallExe) {
        long totalBytes = 0;
        try {
            foreach (string f in Directory.GetFiles(installDir, "*", SearchOption.AllDirectories)) {
                try { totalBytes += new FileInfo(f).Length; } catch { }
            }
        } catch { }
        int sizeKb = (int)Math.Max(1, totalBytes / 1024);

        const string keyPath = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ElectricalDesignStudio";
        using (RegistryKey key = Registry.CurrentUser.CreateSubKey(keyPath)) {
            if (key == null) return;
            key.SetValue("DisplayName", "Electrical Design Studio", RegistryValueKind.String);
            key.SetValue("DisplayVersion", "1.0.0", RegistryValueKind.String);
            key.SetValue("Publisher", "Electrical Design Studio", RegistryValueKind.String);
            key.SetValue("InstallLocation", installDir, RegistryValueKind.String);
            key.SetValue("DisplayIcon", exePath, RegistryValueKind.String);
            key.SetValue("UninstallString", "\"" + uninstallExe + "\"", RegistryValueKind.String);
            key.SetValue("QuietUninstallString", "\"" + uninstallExe + "\" /S", RegistryValueKind.String);
            key.SetValue("InstallDate", DateTime.Now.ToString("yyyyMMdd"), RegistryValueKind.String);
            key.SetValue("NoModify", 1, RegistryValueKind.DWord);
            key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            key.SetValue("EstimatedSize", sizeKb, RegistryValueKind.DWord);
        }
    }

    private static void CreateShortcut(string lnkPath, string targetPath, string workingDir) {
        Type shellType = Type.GetTypeFromProgID("WScript.Shell");
        object shell = Activator.CreateInstance(shellType);
        object shortcut = shellType.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { lnkPath });
        Type scType = shortcut.GetType();
        scType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath });
        scType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { workingDir });
        scType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath + ",0" });
        scType.InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { "Electrical Design Studio" });
        scType.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
    }
}

class SetupForm : Form {
    private Label lblStatus;
    private ProgressBar progress;
    private Button btnInstall;
    private Button btnCancel;
    private CheckBox chkLaunch;

    public SetupForm() {
        Text = "Cài đặt Electrical Design Studio";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.White;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        ClientSize = new Size(540, 320);
        Font = new Font("Segoe UI", 9.5f);

        // Top Emerald Header Banner
        var header = new Panel {
            BackColor = Color.FromArgb(13, 102, 82),
            Dock = DockStyle.Top,
            Height = 76
        };
        var lblTitle = new Label {
            Text = "Electrical Design Studio",
            Font = new Font("Segoe UI", 15f, FontStyle.Bold),
            ForeColor = Color.White,
            Location = new Point(24, 14),
            AutoSize = true,
            UseMnemonic = false
        };
        var lblSub = new Label {
            Text = "Bảng tính phụ tải Excel (Note đỏ) & Sơ đồ đơn tuyến AutoCAD",
            Font = new Font("Segoe UI", 9.2f),
            ForeColor = Color.FromArgb(209, 250, 229),
            Location = new Point(26, 46),
            AutoSize = true,
            UseMnemonic = false
        };
        header.Controls.AddRange(new Control[] { lblTitle, lblSub });

        // Install location card
        var pathBox = new Panel {
            BackColor = Color.FromArgb(243, 244, 246),
            Location = new Point(24, 94),
            Size = new Size(492, 62),
            BorderStyle = BorderStyle.FixedSingle
        };
        var lblPathHeader = new Label {
            Text = "Thư mục cài đặt:",
            Font = new Font("Segoe UI", 8.8f, FontStyle.Bold),
            ForeColor = Color.FromArgb(55, 65, 81),
            Location = new Point(12, 8),
            AutoSize = true,
            UseMnemonic = false
        };
        var lblPathVal = new Label {
            Text = SetupProgram.DefaultInstallDir(),
            Font = new Font("Segoe UI", 9f),
            ForeColor = Color.FromArgb(17, 24, 39),
            Location = new Point(12, 28),
            Size = new Size(466, 26),
            AutoEllipsis = true,
            UseMnemonic = false
        };
        pathBox.Controls.AddRange(new Control[] { lblPathHeader, lblPathVal });

        // Status + Progress
        lblStatus = new Label {
            Text = "Sẵn sàng cài đặt. Phần mềm sẽ tự tạo biểu tượng ngoài Desktop.",
            ForeColor = Color.FromArgb(75, 85, 99),
            Location = new Point(24, 172),
            Size = new Size(492, 22),
            UseMnemonic = false
        };
        progress = new ProgressBar {
            Location = new Point(24, 198),
            Size = new Size(492, 16),
            Style = ProgressBarStyle.Continuous
        };
        chkLaunch = new CheckBox {
            Text = "Mở phần mềm ngay sau khi cài đặt xong",
            Checked = true,
            ForeColor = Color.FromArgb(31, 41, 55),
            Location = new Point(24, 226),
            AutoSize = true,
            UseMnemonic = false
        };

        // Footer bar with clean buttons (zero overlap)
        var footer = new Panel {
            BackColor = Color.FromArgb(249, 250, 251),
            Dock = DockStyle.Bottom,
            Height = 58
        };
        var divider = new Panel {
            BackColor = Color.FromArgb(229, 231, 235),
            Dock = DockStyle.Top,
            Height = 1
        };
        btnInstall = new Button {
            Text = "Cài đặt",
            Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
            BackColor = Color.FromArgb(13, 102, 82),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Location = new Point(308, 13),
            Size = new Size(110, 33)
        };
        btnInstall.FlatAppearance.BorderSize = 0;

        btnCancel = new Button {
            Text = "Đóng",
            Font = new Font("Segoe UI", 9.5f),
            BackColor = Color.White,
            ForeColor = Color.FromArgb(55, 65, 81),
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Location = new Point(426, 13),
            Size = new Size(90, 33)
        };
        btnCancel.FlatAppearance.BorderColor = Color.FromArgb(209, 213, 219);
        footer.Controls.AddRange(new Control[] { divider, btnInstall, btnCancel });

        bool finished = false;
        btnCancel.Click += (s, e) => Close();
        btnInstall.Click += async (s, e) => {
            if (finished) {
                Close();
                return;
            }
            btnInstall.Enabled = false;
            btnCancel.Enabled = false;
            chkLaunch.Enabled = false;
            lblStatus.ForeColor = Color.FromArgb(75, 85, 99);
            progress.Style = ProgressBarStyle.Marquee;
            try {
                string exePath = await Task.Run(() => SetupProgram.InstallApp(msg => {
                    BeginInvoke((Action)(() => lblStatus.Text = msg));
                }));
                progress.Style = ProgressBarStyle.Continuous;
                progress.Value = 100;
                finished = true;
                lblStatus.Text = "✓ Cài đặt hoàn tất! Biểu tượng phần mềm đã sẵn sàng ngoài Desktop.";
                lblStatus.ForeColor = Color.FromArgb(13, 102, 82);
                btnInstall.Text = "Hoàn tất";
                btnInstall.Enabled = true;
                btnCancel.Visible = false;
                if (chkLaunch.Checked) {
                    Process.Start(new ProcessStartInfo(exePath) {
                        WorkingDirectory = Path.GetDirectoryName(exePath),
                        UseShellExecute = true
                    });
                }
            } catch (Exception ex) {
                progress.Style = ProgressBarStyle.Continuous;
                progress.Value = 0;
                btnInstall.Text = "Thử lại";
                btnInstall.Enabled = true;
                btnCancel.Enabled = true;
                chkLaunch.Enabled = true;
                lblStatus.Text = "Lỗi cài đặt: " + ex.Message;
                lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
            }
        };

        Controls.AddRange(new Control[] { header, pathBox, lblStatus, progress, chkLaunch, footer });
    }
}
"""


UNINSTALLER_CS = r"""
using Microsoft.Win32;
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;

static class UninstallProgram {
    [STAThread]
    static void Main(string[] args) {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        bool silent = args.Length > 0 && args[0].Equals("/S", StringComparison.OrdinalIgnoreCase);
        if (silent) {
            PerformUninstall(null);
            return;
        }
        Application.Run(new UninstallForm());
    }

    internal static string InstallDir() {
        string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Path.Combine(local, "Programs", "ElectricalDesignStudio");
    }

    internal static void PerformUninstall(Action<string> onProgress) {
        string dir = InstallDir();
        if (onProgress != null) onProgress("Đang gỡ biểu tượng trên Desktop và Start Menu...");

        string desktopLnk = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
            "Electrical Design Studio.lnk"
        );
        try { if (File.Exists(desktopLnk)) File.Delete(desktopLnk); } catch { }

        string startMenuDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.StartMenu),
            "Programs", "Electrical Design Studio"
        );
        try { if (Directory.Exists(startMenuDir)) Directory.Delete(startMenuDir, true); } catch { }

        if (onProgress != null) onProgress("Đang xóa đăng ký phần mềm khỏi Windows...");
        try {
            Registry.CurrentUser.DeleteSubKeyTree(
                @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ElectricalDesignStudio",
                false
            );
        } catch { }

        if (onProgress != null) onProgress("Đang dọn dẹp thư mục cài đặt...");
        if (Directory.Exists(dir)) {
            // Schedule self-cleanup right after Uninstall.exe exits
            var psi = new ProcessStartInfo("cmd.exe", "/c ping 127.0.0.1 -n 3 > nul & rmdir /s /q \"" + dir + "\"") {
                CreateNoWindow = true,
                UseShellExecute = false,
                WindowStyle = ProcessWindowStyle.Hidden
            };
            Process.Start(psi);
        }
    }
}

class UninstallForm : Form {
    private Label lblStatus;
    private ProgressBar progress;
    private Button btnUninstall;
    private Button btnCancel;
    private bool finished = false;

    public UninstallForm() {
        Text = "Gỡ cài đặt Electrical Design Studio";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.White;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        ClientSize = new Size(500, 260);
        Font = new Font("Segoe UI", 9.5f);

        var header = new Panel {
            BackColor = Color.FromArgb(153, 27, 27),
            Dock = DockStyle.Top,
            Height = 72
        };
        var lblTitle = new Label {
            Text = "Gỡ cài đặt Electrical Design Studio",
            Font = new Font("Segoe UI", 14f, FontStyle.Bold),
            ForeColor = Color.White,
            Location = new Point(24, 14),
            AutoSize = true,
            UseMnemonic = false
        };
        var lblSub = new Label {
            Text = "Xóa phần mềm, biểu tượng Desktop và đăng ký khỏi máy tính",
            Font = new Font("Segoe UI", 9.2f),
            ForeColor = Color.FromArgb(254, 226, 226),
            Location = new Point(26, 44),
            AutoSize = true,
            UseMnemonic = false
        };
        header.Controls.AddRange(new Control[] { lblTitle, lblSub });

        lblStatus = new Label {
            Text = "Bạn có chắc chắn muốn gỡ cài đặt Electrical Design Studio?\n(Các file Excel và bản vẽ AutoCAD của bạn sẽ không bị ảnh hưởng.)",
            ForeColor = Color.FromArgb(55, 65, 81),
            Location = new Point(24, 94),
            Size = new Size(452, 46),
            UseMnemonic = false
        };
        progress = new ProgressBar {
            Location = new Point(24, 154),
            Size = new Size(452, 16),
            Style = ProgressBarStyle.Continuous
        };

        var footer = new Panel {
            BackColor = Color.FromArgb(249, 250, 251),
            Dock = DockStyle.Bottom,
            Height = 58
        };
        var divider = new Panel {
            BackColor = Color.FromArgb(229, 231, 235),
            Dock = DockStyle.Top,
            Height = 1
        };
        btnUninstall = new Button {
            Text = "Gỡ cài đặt",
            Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
            BackColor = Color.FromArgb(185, 28, 28),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Location = new Point(268, 13),
            Size = new Size(110, 33)
        };
        btnUninstall.FlatAppearance.BorderSize = 0;

        btnCancel = new Button {
            Text = "Hủy",
            Font = new Font("Segoe UI", 9.5f),
            BackColor = Color.White,
            ForeColor = Color.FromArgb(55, 65, 81),
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Location = new Point(386, 13),
            Size = new Size(90, 33)
        };
        btnCancel.FlatAppearance.BorderColor = Color.FromArgb(209, 213, 219);
        footer.Controls.AddRange(new Control[] { divider, btnUninstall, btnCancel });

        btnCancel.Click += (s, e) => Close();
        btnUninstall.Click += async (s, e) => {
            if (finished) {
                Close();
                return;
            }
            btnUninstall.Enabled = false;
            btnCancel.Enabled = false;
            progress.Style = ProgressBarStyle.Marquee;
            try {
                await Task.Run(() => UninstallProgram.PerformUninstall(msg => {
                    BeginInvoke((Action)(() => lblStatus.Text = msg));
                }));
                progress.Style = ProgressBarStyle.Continuous;
                progress.Value = 100;
                finished = true;
                lblStatus.Text = "✓ Đã gỡ cài đặt Electrical Design Studio hoàn tất!";
                lblStatus.ForeColor = Color.FromArgb(13, 102, 82);
                btnUninstall.BackColor = Color.FromArgb(13, 102, 82);
                btnUninstall.Text = "Đóng";
                btnUninstall.Enabled = true;
                btnCancel.Visible = false;
            } catch (Exception ex) {
                progress.Style = ProgressBarStyle.Continuous;
                progress.Value = 0;
                btnUninstall.Enabled = true;
                btnCancel.Enabled = true;
                lblStatus.Text = "Lỗi gỡ cài đặt: " + ex.Message;
                lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
            }
        };

        Controls.AddRange(new Control[] { header, lblStatus, progress, footer });
    }
}
"""


def find_csc() -> Path:
    framework = Path(os.environ["WINDIR"]) / "Microsoft.NET"
    for flavor in ("Framework64", "Framework"):
        cand = framework / flavor / "v4.0.30319" / "csc.exe"
        if cand.is_file():
            return cand
    raise FileNotFoundError("Không tìm thấy trình biên dịch .NET Framework (csc.exe).")


def build_installer() -> Path:
    if not (SOURCE_DIR / "ElectricalDesignStudio.exe").is_file():
        raise FileNotFoundError(f"Chưa có bản build tại {SOURCE_DIR}. Hãy chạy build_desktop.py trước.")

    csc = find_csc()
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        payload_zip = tmp_dir / "payload.zip"
        cs_file = tmp_dir / "setup.cs"
        uninst_cs = tmp_dir / "uninstall.cs"
        uninst_exe = tmp_dir / "Uninstall.exe"

        uninst_cs.write_text(UNINSTALLER_CS, encoding="utf-8-sig")
        icon_file = ROOT / "src" / "excel_mcp" / "assets" / "app.ico"
        icon_arg = [f"/win32icon:{icon_file}"] if icon_file.is_file() else []
        subprocess.run([
            str(csc),
            "/nologo",
            "/target:winexe",
            "/optimize+",
            "/reference:System.Windows.Forms.dll",
            "/reference:System.Drawing.dll",
            *icon_arg,
            f"/out:{uninst_exe}",
            str(uninst_cs),
        ], check=True)

        skip_names = {"TAO_SHORTCUT_DESKTOP.bat", "Huong_Dan_Su_Dung_Electrical_Design_Studio.docx", "Uninstall.exe"}
        with zipfile.ZipFile(payload_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            for item in SOURCE_DIR.rglob("*"):
                rel = item.relative_to(SOURCE_DIR)
                if rel.name in skip_names:
                    continue
                if item.is_file():
                    zf.write(item, rel.as_posix())
            zf.write(uninst_exe, "Uninstall.exe")

        cs_file.write_text(INSTALLER_CS, encoding="utf-8-sig")
        cmd = [
            str(csc),
            "/nologo",
            "/target:winexe",
            "/optimize+",
            "/reference:System.Windows.Forms.dll",
            "/reference:System.Drawing.dll",
            "/reference:System.IO.Compression.dll",
            "/reference:System.IO.Compression.FileSystem.dll",
            *icon_arg,
            f"/resource:{payload_zip},payload.zip",
            f"/out:{OUTPUT_EXE}",
            str(cs_file),
        ]
        subprocess.run(cmd, check=True)

    import shutil
    root_copy = ROOT / "ElectricalDesignStudio_Setup.exe"
    shutil.copy2(OUTPUT_EXE, root_copy)
    size_mb = OUTPUT_EXE.stat().st_size / (1024 * 1024)
    print(f"BUILT_INSTALLER: {OUTPUT_EXE} ({size_mb:.1f} MB)")
    print(f"COPIED_TO:       {root_copy}")
    return OUTPUT_EXE


if __name__ == "__main__":
    build_installer()

