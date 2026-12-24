import json
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
import atexit
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import messagebox
from typing import Optional

if sys.platform == "win32":
    import winreg


CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
VC_REDIST_OK_EXIT_CODES = {0, 1638, 3010, 5100}


@dataclass
class LockState:
    lock_file: Path
    pid: int


class OpenURLLauncherApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("OpenURL 抓取工具")
        self.root.geometry("820x560")
        self.root.resizable(False, False)

        self.base_dir = Path(__file__).resolve().parent
        # 不再写死路径，运行时自动探测
        self.chrome_path: Optional[Path] = None
        self.vc_redist = self.base_dir / "VC_redist.x64.exe"
        self.scraper = self.base_dir / "openurl_scrape_browser.py"
        self.init_marker = self.base_dir / ".openurl_initialized"
        self.lock_state = LockState(lock_file=self.base_dir / ".launcher.lock", pid=os.getpid())

        self.log_queue: "queue.Queue[str]" = queue.Queue()
        self.scraper_running = False
        self.last_output_csv = ""

        self._acquire_lock()
        atexit.register(self._release_lock)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        self._build_ui()
        self._log("启动面板已就绪。")
        self._log(f"工作目录: {self.base_dir}")
        self._refresh_status_text()
        self._pump_logs()
        self.root.after(400, self._prompt_init_if_needed)

    def _build_ui(self):
        self.title_label = tk.Label(
            self.root,
            text="正在检查环境...",
            font=("Microsoft YaHei UI", 12, "bold"),
        )
        self.title_label.pack(anchor="w", padx=16, pady=(14, 6))

        self.chrome_hint = tk.Label(
            self.root,
            text="需要已安装 Google Chrome 浏览器（将自动检测安装位置）",
            font=("Microsoft YaHei UI", 10),
        )
        self.chrome_hint.pack(anchor="w", padx=16, pady=(0, 10))

        btns = tk.Frame(self.root)
        btns.pack(fill="x", padx=16, pady=(0, 12))

        self.btn_init = tk.Button(
            btns, text="一键初始化", width=16, height=2, command=self.init_once
        )
        self.btn_init.pack(side="left", padx=(0, 10))

        self.btn_start = tk.Button(
            btns, text="开始抓取", width=16, height=2, command=self.start_scraper
        )
        self.btn_start.pack(side="left", padx=(0, 10))

        self.btn_check = tk.Button(
            btns, text="检查 Chrome", width=16, height=2, command=self.check_chrome
        )
        self.btn_check.pack(side="left")

        self.log_text = tk.Text(self.root, height=24, width=110, state="disabled")
        self.log_text.pack(fill="both", expand=True, padx=16, pady=(0, 16))

    def _log(self, msg: str):
        ts = time.strftime("%H:%M:%S")
        self.log_queue.put(f"[{ts}] {msg}")

    def _pump_logs(self):
        try:
            while True:
                line = self.log_queue.get_nowait()
                self.log_text.configure(state="normal")
                self.log_text.insert("end", line + "\n")
                self.log_text.see("end")
                self.log_text.configure(state="disabled")
        except queue.Empty:
            pass
        self.root.after(150, self._pump_logs)

    def _refresh_status_text(self):
        self._sync_init_marker_if_ready()
        if self._is_initialized():
            self.title_label.configure(text="环境已就绪，准备好 Excel 后点击「开始抓取」。")
            self._log("检测到 Python 依赖与 VC++ 运行库均已就绪，可直接开始抓取。")
        elif self._deps_available() and not self._vc_redist_requirement_met():
            self.title_label.configure(text="还需安装 VC++ 运行库，请点击「一键初始化」。")
            self._log("Python 依赖已就绪，但未检测到 VC++ 运行库，请完成初始化。")
        else:
            self.title_label.configure(text="首次使用需要先完成「一键初始化」。")
            self._log("尚未检测到所需依赖，请先完成环境初始化。")

    def _deps_available(self) -> bool:
        rc = subprocess.run(
            [sys.executable, "-c", "import playwright, openpyxl, bs4"],
            cwd=str(self.base_dir),
            capture_output=True,
            text=True,
        ).returncode
        return rc == 0

    def _vc_redist_installed(self) -> bool:
        if sys.platform != "win32":
            return True
        registry_paths = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\x64"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\VisualStudio\14.0\VC\Runtimes\x64"),
        ]
        for hive, subkey in registry_paths:
            try:
                with winreg.OpenKey(hive, subkey) as key:
                    installed, _ = winreg.QueryValueEx(key, "Installed")
                    if installed == 1:
                        return True
            except OSError:
                continue
        return False

    def _vc_redist_requirement_met(self) -> bool:
        if sys.platform != "win32":
            return True
        return self._vc_redist_installed()

    def _is_initialized(self) -> bool:
        return self._deps_available() and self._vc_redist_requirement_met()

    def _sync_init_marker_if_ready(self):
        if self._is_initialized() and not self.init_marker.exists():
            try:
                self._write_init_marker()
            except Exception:
                pass

    def _write_init_marker(self):
        payload = {
            "initialized_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            "python": sys.executable,
            "vc_redist_installed": self._vc_redist_installed(),
        }
        self.init_marker.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    def _ensure_vc_redist(self) -> bool:
        if self._vc_redist_installed():
            self._log("VC++ 运行库已安装，跳过。")
            return True
        if not self.vc_redist.exists():
            self._log(f"未找到 VC_redist.x64.exe: {self.vc_redist}")
            return False

        self._log("未检测到 VC++ 运行库，正在安装 VC_redist.x64.exe ...")
        rc = self._run_cmd([str(self.vc_redist), "/install", "/quiet", "/norestart"])
        if rc in VC_REDIST_OK_EXIT_CODES:
            if rc == 1638:
                self._log("VC++ 运行库已存在（或已安装更高版本），无需重复安装。")
            elif rc == 3010:
                self._log("VC++ 运行库安装完成（建议重启系统）。")
            else:
                self._log("VC++ 运行库安装完成。")
            return self._vc_redist_installed() or rc in VC_REDIST_OK_EXIT_CODES

        self._log(f"VC++ 运行库安装失败，返回码: {rc}")
        return False

    def _prompt_init_if_needed(self):
        self._sync_init_marker_if_ready()
        if self._is_initialized():
            return
        should_init = messagebox.askyesno(
            "首次使用引导",
            "检测到环境尚未完全就绪。\n\n"
            "可能需要安装：\n"
            "- Python 依赖（playwright、openpyxl、beautifulsoup4）\n"
            "- VC++ 运行库（VC_redist.x64.exe）\n\n"
            "是否现在开始一键初始化？",
        )
        if should_init:
            self.init_once(auto_prompt=False)
        else:
            self._log("已跳过自动初始化，可稍后手动点击「一键初始化」。")

    def _is_pid_running(self, pid: int) -> bool:
        if pid <= 0:
            return False
        try:
            out = subprocess.check_output(
                ["tasklist", "/FI", f"PID eq {pid}"],
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="ignore",
            )
            return str(pid) in out
        except Exception:
            return False

    def _acquire_lock(self):
        lock = self.lock_state.lock_file
        if lock.exists():
            try:
                old_pid = int(lock.read_text(encoding="utf-8").strip())
            except Exception:
                old_pid = -1

            if self._is_pid_running(old_pid):
                should_kill = messagebox.askyesno(
                    "检测到上次未正常关闭",
                    f"检测到已有启动面板进程 (PID={old_pid})。\n"
                    "是否自动结束旧进程并继续启动？",
                )
                if not should_kill:
                    raise SystemExit(1)
                try:
                    subprocess.run(
                        ["taskkill", "/PID", str(old_pid), "/F"],
                        check=False,
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                    )
                except Exception:
                    pass
                time.sleep(0.3)

            try:
                lock.unlink(missing_ok=True)
            except Exception:
                pass

        lock.write_text(str(self.lock_state.pid), encoding="utf-8")

    def _release_lock(self):
        lock = self.lock_state.lock_file
        try:
            if lock.exists():
                current = lock.read_text(encoding="utf-8").strip()
                if current == str(self.lock_state.pid):
                    lock.unlink(missing_ok=True)
        except Exception:
            pass

    def _on_close(self):
        self._release_lock()
        self.root.destroy()

    def _run_cmd(self, cmd, cwd=None):
        proc = subprocess.Popen(
            cmd,
            cwd=str(cwd or self.base_dir),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            shell=False,
            creationflags=CREATE_NO_WINDOW if sys.platform == "win32" else 0,
        )
        assert proc.stdout is not None
        for line in proc.stdout:
            self._log(line.rstrip())
        proc.wait()
        return proc.returncode

    def _set_busy(self, busy: bool):
        state = "disabled" if busy else "normal"
        self.btn_init.configure(state=state)
        self.btn_start.configure(state=state)
        self.btn_check.configure(state=state)

    def _find_chrome(self) -> Optional[Path]:
        """在多个位置查找 Chrome：环境变量、常见路径、注册表、PATH。"""
        candidates = []

        # 1) 根据环境变量拼接（兼容系统盘不是 C: 的情况）
        for env_var in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_var)
            if base:
                candidates.append(Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe")

        # 2) 固定常见路径（兜底，防止环境变量缺失）
        candidates.extend(
            [
                Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
                Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
                Path.home() / "AppData" / "Local" / "Google" / "Chrome" / "Application" / "chrome.exe",
            ]
        )

        # 3) 注册表 App Paths（Chrome 安装时会写入这里，最可靠）
        if sys.platform == "win32":
            reg_paths = [
                (winreg.HKEY_LOCAL_MACHINE,
                 r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
                (winreg.HKEY_LOCAL_MACHINE,
                 r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
                (winreg.HKEY_CURRENT_USER,
                 r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
            ]
            for hive, subkey in reg_paths:
                try:
                    with winreg.OpenKey(hive, subkey) as key:
                        path, _ = winreg.QueryValueEx(key, "")
                        if path:
                            # 注册表值可能带引号
                            candidates.append(Path(str(path).strip('"').strip()))
                except OSError:
                    continue

        # 4) PATH 中查找（绿色版 / 手动加入 PATH 的情况）
        for name in ("chrome", "chrome.exe"):
            which = shutil.which(name)
            if which:
                candidates.append(Path(which))
                break

        for p in candidates:
            try:
                if p and p.exists() and p.is_file():
                    return p
            except OSError:
                continue
        return None

    def _ensure_chrome(self) -> bool:
        found = self._find_chrome()
        if found:
            self.chrome_path = found
            try:
                self.chrome_hint.configure(text=f"已检测到 Chrome: {found}")
            except Exception:
                pass
            self._log(f"Chrome 检查通过: {found}")
            return True

        messagebox.showwarning(
            "未找到 Chrome",
            "未在本机检测到 Google Chrome，请先安装浏览器。\n\n"
            "已尝试以下查找方式：\n"
            "- 环境变量 PROGRAMFILES / PROGRAMFILES(X86) / LOCALAPPDATA\n"
            "- 常见安装目录（Program Files / Program Files (x86) / 用户目录）\n"
            "- 注册表 App Paths\\chrome.exe\n"
            "- 系统 PATH",
        )
        if messagebox.askyesno("下载 Chrome", "是否现在打开 Chrome 下载页面？"):
            subprocess.Popen(
                ["powershell", "-NoProfile", "-Command",
                 "Start-Process https://www.google.com/chrome/"]
            )
        return False

    def check_chrome(self):
        if self._ensure_chrome():
            messagebox.showinfo("检查结果", f"Chrome 已安装。\n\n路径:\n{self.chrome_path}")

    def init_once(self, auto_prompt: bool = True, on_success=None):
        def worker():
            self._set_busy(True)
            try:
                needs_deps = not self._deps_available()
                needs_vc = not self._vc_redist_requirement_met()

                if not needs_deps and not needs_vc:
                    self._write_init_marker()
                    self._refresh_status_text()
                    self._log("环境已就绪，无需重复初始化。")
                    if auto_prompt:
                        messagebox.showinfo("完成", "环境已就绪，无需重复初始化。")
                    if on_success:
                        self.root.after(0, on_success)
                    return

                self._log("开始初始化...")
                if not self._ensure_chrome():
                    self._log("初始化中止: 未找到 Chrome。")
                    return

                if needs_deps:
                    self._log("检查 Python...")
                    rc = self._run_cmd([sys.executable, "--version"])
                    if rc != 0:
                        messagebox.showerror("Python 异常", "Python 运行检查失败，请重新安装 Python。")
                        return

                    self._log("安装依赖包...")
                    rc = self._run_cmd(
                        [
                            sys.executable,
                            "-m",
                            "pip",
                            "install",
                            "playwright",
                            "openpyxl",
                            "beautifulsoup4",
                        ]
                    )
                    if rc != 0:
                        messagebox.showerror("初始化失败", "依赖安装失败，请检查网络后重试。")
                        return
                else:
                    self._log("Python 依赖已安装，跳过。")

                self._log("抓取使用本机 Chrome，跳过 Playwright 内置浏览器下载。")

                if needs_vc:
                    if not self._ensure_vc_redist():
                        messagebox.showwarning(
                            "VC++ 运行库",
                            "未能安装 VC++ 运行库。\n"
                            f"请确认目录中存在:\n{self.vc_redist}",
                        )
                        return

                if not self._is_initialized():
                    messagebox.showerror("初始化失败", "环境仍未完全就绪，请查看日志后重试。")
                    return

                self._write_init_marker()
                self._refresh_status_text()
                self._log("初始化完成。")
                if auto_prompt:
                    messagebox.showinfo("完成", "初始化完成，现在可以开始抓取了。")
                if on_success:
                    self.root.after(0, on_success)
            finally:
                self._set_busy(False)

        threading.Thread(target=worker, daemon=True).start()

    def start_scraper(self):
        if self.scraper_running:
            messagebox.showinfo("提示", "抓取任务正在进行中，请稍候。")
            return

        if not self._ensure_chrome():
            return
        if not self.scraper.exists():
            messagebox.showerror("启动失败", f"未找到抓取脚本:\n{self.scraper}")
            return

        if not self._is_initialized():
            should_init = messagebox.askyesno(
                "需要先初始化",
                "环境尚未初始化，无法开始抓取。\n是否现在开始一键初始化？",
            )
            if should_init:
                self.init_once(auto_prompt=False, on_success=self.start_scraper)
            return

        def worker():
            self.scraper_running = True
            self._set_busy(True)
            self.last_output_csv = ""
            env = os.environ.copy()
            env["OPENURL_GUI"] = "1"
            cmd = [sys.executable, str(self.scraper), "--gui"]
            self._log("正在启动抓取任务...")
            proc = subprocess.Popen(
                cmd,
                cwd=str(self.base_dir),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                env=env,
                creationflags=CREATE_NO_WINDOW if sys.platform == "win32" else 0,
            )
            assert proc.stdout is not None
            for line in proc.stdout:
                stripped = line.rstrip()
                self._log(stripped)
                if stripped.endswith(".csv") and Path(stripped).name.startswith("抓取结果_"):
                    self.last_output_csv = stripped
            rc = proc.wait()
            self.scraper_running = False
            self._set_busy(False)

            if rc == 0:
                result_path = self.last_output_csv
                self._log("抓取完成，浏览器已关闭。")
                self.root.after(0, lambda: self._show_scrape_done_dialog(result_path))
            else:
                messagebox.showerror("抓取失败", f"抓取进程异常退出，退出码: {rc}")
                self._log(f"抓取失败，退出码: {rc}")

        threading.Thread(target=worker, daemon=True).start()

    def _resolve_result_path(self, csv_path: str) -> Path:
        path = Path(csv_path) if csv_path else Path()
        if not path.name:
            return self.base_dir / path
        if not path.is_absolute():
            path = self.base_dir / path
        return path

    def _open_result_file(self, csv_path: str) -> bool:
        path = self._resolve_result_path(csv_path)
        if not path.exists():
            messagebox.showwarning("文件不存在", f"未找到结果文件:\n{path}", parent=self.root)
            return False
        try:
            os.startfile(str(path))
        except Exception as e:
            messagebox.showerror("打开失败", f"无法打开结果文件:\n{e}", parent=self.root)
            return False
        self._log(f"已打开结果文件: {path}")
        return True

    def _show_scrape_done_dialog(self, csv_path: str):
        if not csv_path:
            matches = sorted(
                self.base_dir.glob("抓取结果_*.csv"),
                key=lambda p: p.stat().st_mtime,
                reverse=True,
            )
            if matches:
                csv_path = str(matches[0])

        dialog = tk.Toplevel(self.root)
        dialog.title("抓取完成")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        display_path = str(self._resolve_result_path(csv_path)) if csv_path else "抓取结果_*.csv"
        tk.Label(
            dialog,
            text="抓取已完成，浏览器窗口已自动关闭。",
            font=("Microsoft YaHei UI", 11, "bold"),
            justify="left",
        ).pack(anchor="w", padx=20, pady=(18, 8))
        tk.Label(
            dialog,
            text=f"结果文件:\n{display_path}",
            font=("Microsoft YaHei UI", 10),
            justify="left",
        ).pack(anchor="w", padx=20, pady=(0, 16))

        btn_row = tk.Frame(dialog)
        btn_row.pack(fill="x", padx=20, pady=(0, 18))

        def open_and_close():
            if self._open_result_file(csv_path):
                dialog.destroy()

        tk.Button(
            btn_row,
            text="打开表格",
            width=14,
            height=1,
            command=open_and_close,
            state="normal" if csv_path else "disabled",
        ).pack(side="left", padx=(0, 10))
        tk.Button(
            btn_row,
            text="关闭",
            width=14,
            height=1,
            command=dialog.destroy,
        ).pack(side="left")

        dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - dialog.winfo_width()) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{max(x, 0)}+{max(y, 0)}")

        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.focus_set()


def main():
    root = tk.Tk()
    OpenURLLauncherApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()