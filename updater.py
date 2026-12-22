# -*- coding: utf-8 -*-
"""
程式內檢查更新

按下主畫面右上角「檢查更新」後，在背景執行緒執行 git pull，
把結果用台灣繁體對話框顯示；更新成功時可選擇立即重新啟動程式。
不影響任何報表產製邏輯。
"""
import os
import shutil
import subprocess
import sys
import threading
from tkinter import messagebox


def _run_git(base_dir, args, timeout=120):
    """在程式資料夾執行 git 指令，回傳 (returncode, 輸出文字)。"""
    kwargs = {}
    if os.name == "nt":
        # Windows 不要跳出黑色命令視窗
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    proc = subprocess.run(
        ["git"] + args,
        cwd=base_dir,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
        **kwargs,
    )
    output = (proc.stdout or "") + (proc.stderr or "")
    return proc.returncode, output.strip()


def _classify_failure(output):
    """把 git pull 的失敗輸出翻成好懂的台灣繁體原因。"""
    low = output.lower()
    if "local changes" in low or "would be overwritten" in low or "not possible to fast-forward" in low or "divergent" in low:
        return "本機程式有改動，跟新版衝突，所以沒有更新。\n請先備份你改過的檔案，或改用「更新程式.bat」看詳細訊息。"
    if "could not resolve host" in low or "failed to connect" in low or "network" in low or "timed out" in low:
        return "連不上網路或 GitHub，請確認網路正常後再試一次。"
    if "authentication" in low or "permission denied" in low or "could not read username" in low:
        return "GitHub 登入驗證失敗（這是私人專案）。\n請先在這台電腦登入 GitHub，或改用「更新程式.bat」更新。"
    return "更新失敗，請改用程式資料夾裡的「更新程式.bat」更新，或把下面的訊息截圖回報。"


def _do_update(base_dir, on_progress=None):
    """實際執行更新，回傳 (狀態, 訊息)。狀態：latest / updated / error。"""
    if getattr(sys, "frozen", False):
        return _do_update_frozen(base_dir, on_progress=on_progress)
    if not os.path.isdir(os.path.join(base_dir, ".git")):
        return "error", "這個程式資料夾不是用 git 下載的（例如 ZIP 解壓），無法自動更新。\n請改用 git clone 下載一份，之後就能在程式內更新。"
    if shutil.which("git") is None:
        return "error", "這台電腦沒有安裝 git，無法自動更新。\n請先安裝 Git（git-scm.com），或改用「更新程式.bat」看提示。"

    try:
        _, before = _run_git(base_dir, ["rev-parse", "HEAD"], timeout=30)
        code, output = _run_git(base_dir, ["pull", "--ff-only"])
        if code != 0:
            detail = output[-500:] if output else ""
            msg = _classify_failure(output)
            if detail:
                msg += f"\n\n（git 訊息）\n{detail}"
            return "error", msg
        _, after = _run_git(base_dir, ["rev-parse", "HEAD"], timeout=30)
    except subprocess.TimeoutExpired:
        return "error", "更新逾時，可能是網路太慢或連不上 GitHub。\n請確認網路後再試一次，或改用「更新程式.bat」。"
    except Exception as e:
        return "error", f"更新時發生錯誤：{e}\n請改用程式資料夾裡的「更新程式.bat」更新。"

    if before and after and before == after:
        return "latest", "已經是最新版，不用更新。"
    return "updated", "更新完成！\n新版要重新開啟程式才會生效。\n\n要立即重新啟動嗎？（目前填寫的內容會先自動存檔）"


def _clean_env_for_restart():
    """移除 PyInstaller 單檔執行檔注入的暫存環境變數，避免新行程指向即將被刪除的舊 _MEI 目錄。"""
    env = os.environ.copy()
    for key in (
        "_MEIPASS2",
        "_PYI_APPLICATION_HOME_DIR",
        "_PYI_ARCHIVE_FILE",
        "_PYI_PARENT_PROCESS_LEVEL",
        "_PYI_SPLASH_IPC",
        "TCL_LIBRARY",
        "TK_LIBRARY",
        "PYTHONHOME",
        "PYTHONPATH",
    ):
        env.pop(key, None)

    meipass = getattr(sys, "_MEIPASS", None)
    if meipass and "PATH" in env:
        norm_mei = os.path.normcase(os.path.abspath(meipass))
        parts = [
            p for p in env["PATH"].split(os.pathsep)
            if p and os.path.normcase(os.path.abspath(p)) != norm_mei
        ]
        env["PATH"] = os.pathsep.join(parts)
    return env


def _restart(base_dir):
    """關掉目前程式，再以乾淨環境重新開啟（打包版開新 exe，原始碼版開 app.py）。"""
    env = _clean_env_for_restart()
    if getattr(sys, "frozen", False):
        kwargs = {"cwd": base_dir, "env": env, "close_fds": True}
        if os.name == "nt":
            detached = getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
            new_group = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
            kwargs["creationflags"] = detached | new_group
        subprocess.Popen([os.path.abspath(sys.executable)], **kwargs)
        return
    app_py = os.path.join(base_dir, "app.py")
    python = sys.executable
    # 用 pythonw 避免多跳一個黑色視窗（若存在）
    if os.name == "nt":
        pythonw = os.path.join(os.path.dirname(python), "pythonw.exe")
        if os.path.exists(pythonw):
            python = pythonw
    kwargs = {"cwd": base_dir, "env": env, "close_fds": True}
    if os.name == "nt":
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    subprocess.Popen([python, app_py], **kwargs)


def check_has_update_silent(base_dir, on_update_available):
    """
    啟動時背景靜默檢查是否有新版本（不影響啟動速度，無更新或離線時完全靜默）。
    有新版本時呼叫 on_update_available(version_label)。
    """
    def _worker():
        try:
            if getattr(sys, "frozen", False):
                token = _get_github_token(base_dir)
                headers = {
                    "Accept": "application/vnd.github+json",
                    "User-Agent": "land-report-generator-updater",
                }
                if token:
                    headers["Authorization"] = f"Bearer {token}"
                ssl_ctx = ssl.create_default_context()
                req = urllib.request.Request(_RELEASES_API, headers=headers)
                with urllib.request.urlopen(req, timeout=15, context=ssl_ctx) as resp:
                    release = json.load(resp)
                tag = release.get("tag_name", "")
                latest = _parse_release_tag(tag)
                if latest is not None and latest > _current_version():
                    on_update_available(tag)
            else:
                if not os.path.isdir(os.path.join(base_dir, ".git")):
                    return
                if shutil.which("git") is None:
                    return
                code, _ = _run_git(base_dir, ["fetch", "--quiet", "origin"], timeout=20)
                if code != 0:
                    return
                code, out = _run_git(base_dir, ["rev-list", "--count", "HEAD..origin/main"], timeout=10)
                if code == 0 and out.strip().isdigit() and int(out.strip()) > 0:
                    on_update_available(f"{out.strip()} 個更新")
        except Exception:
            pass

    threading.Thread(target=_worker, daemon=True).start()


def check_for_updates(parent, base_dir, on_restart=None, on_progress=None, on_done=None):
    """
    檢查更新入口（給 app.py 的按鈕呼叫）。
    parent：主視窗；base_dir：程式資料夾；
    on_restart：重新啟動前要先做的事（例如存檔），可省略；
    on_progress(btn_text, status_text)：即時回報檢查／下載進度（主執行緒呼叫）；
    on_done(status)：結束後恢復按鈕狀態（主執行緒呼叫）。
    """
    # 避免重複點擊同時跑兩個更新
    if getattr(parent, "_updating", False):
        messagebox.showinfo("檢查更新", "正在檢查更新中，請稍候…", parent=parent)
        return
    parent._updating = True

    def notify_progress(btn_text, status_text):
        if on_progress is None:
            return
        def _apply():
            try:
                if parent.winfo_exists():
                    on_progress(btn_text, status_text)
            except Exception:
                pass
        try:
            parent.after(0, _apply)
        except Exception:
            pass

    # 第一下點擊立即顯示回饋，避免使用者以為沒反應
    if on_progress is not None:
        try:
            on_progress("⏳ 檢查中…", "⏳ 正在連線 GitHub 檢查更新，請稍候…")
        except Exception:
            pass

    def worker():
        status, msg = _do_update(base_dir, on_progress=notify_progress)

        def show_result():
            parent._updating = False
            if status == "latest":
                if on_done is not None:
                    on_done(status)
                messagebox.showinfo("檢查更新", msg, parent=parent)
            elif status == "updated":
                if on_progress is not None:
                    try:
                        on_progress("✅ 正在重啟…", "✅ 更新完成！正在自動存檔並重新啟動程式…")
                    except Exception:
                        pass

                def _auto_restart():
                    try:
                        if on_restart is not None:
                            on_restart()
                        _restart(base_dir)
                        parent.destroy()
                    except Exception as e:
                        if on_done is not None:
                            on_done("error")
                        messagebox.showerror(
                            "重新啟動失敗",
                            f"更新已完成，但自動重新啟動失敗：{e}\n請手動關閉程式後再重新開啟。",
                            parent=parent,
                        )

                # 稍候 0.6 秒讓使用者看到完成提示，隨即自動重啟
                parent.after(600, _auto_restart)
            else:
                if on_done is not None:
                    on_done(status)
                messagebox.showerror("檢查更新", msg, parent=parent)

        # 對話框要在主執行緒顯示
        try:
            if parent.winfo_exists():
                parent.after(0, show_result)
        except Exception:
            pass

    threading.Thread(target=worker, daemon=True).start()


# ---------------- 打包版（.exe）更新：GitHub Releases ----------------
import glob
import json
import re
import ssl
import time
import urllib.error
import urllib.request

_RELEASES_API = "https://api.github.com/repos/stwebber/land-report-generator/releases/latest"
_ASSET_NAME = "land-report-generator.exe"


def cleanup_update_files(base_dir=None):
    """背景自動清除上次更新遺留的暫存檔（*.exe.old / *.exe.new）。"""
    def _worker():
        candidates = set()
        if getattr(sys, "frozen", False):
            exe_path = os.path.abspath(sys.executable)
            candidates.add(exe_path + ".old")
            candidates.add(exe_path + ".new")
        if base_dir and os.path.isdir(base_dir):
            for pat in ("*.exe.old", "*.exe.new", "*.exe.old.*"):
                for p in glob.glob(os.path.join(base_dir, pat)):
                    candidates.add(p)
        if not candidates:
            return
        # 剛重啟時舊行程可能還在釋放檔案鎖，稍候並重試幾次
        for attempt in range(6):
            remaining = []
            for path in list(candidates):
                if not os.path.exists(path):
                    continue
                try:
                    os.remove(path)
                except OSError:
                    remaining.append(path)
            if not remaining:
                return
            candidates = set(remaining)
            time.sleep(1.0 if attempt > 0 else 1.5)

    threading.Thread(target=_worker, daemon=True).start()


def _parse_release_tag(tag):
    """tag 格式 v2.0.0-build123，回傳 ((2,0,0), 123)，解析失敗回 None。"""
    m = re.match(r"v?(\d+)\.(\d+)\.(\d+)(?:-build(\d+))?", tag or "")
    if not m:
        return None
    return (int(m.group(1)), int(m.group(2)), int(m.group(3))), int(m.group(4) or 0)


def _current_version():
    try:
        from version import APP_VERSION, BUILD_NUMBER
        parts = tuple(int(x) for x in APP_VERSION.split("."))
        return parts, int(BUILD_NUMBER)
    except Exception:
        return (0, 0, 0), 0


def _get_github_token(base_dir=None):
    """嘗試取得 GitHub Token（環境變數 -> 本機 token 檔 -> gh CLI），失敗回傳 None。"""
    for env_name in ("GITHUB_TOKEN", "GH_TOKEN"):
        val = (os.environ.get(env_name) or "").strip()
        if val:
            return val

    if base_dir:
        for fname in ("github_token.txt", ".github_token"):
            fpath = os.path.join(base_dir, fname)
            if os.path.isfile(fpath):
                try:
                    with open(fpath, "r", encoding="utf-8") as f:
                        val = f.read().strip()
                    if val:
                        return val
                except Exception:
                    pass

    gh_exe = shutil.which("gh")
    if not gh_exe and os.name == "nt":
        for cand in (
            r"C:\Program Files\GitHub CLI\gh.exe",
            r"C:\Program Files (x86)\GitHub CLI\gh.exe",
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "GitHub CLI", "gh.exe"),
        ):
            if cand and os.path.isfile(cand):
                gh_exe = cand
                break

    if gh_exe:
        try:
            kwargs = {}
            if os.name == "nt":
                kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            proc = subprocess.run(
                [gh_exe, "auth", "token"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=10,
                **kwargs,
            )
            if proc.returncode == 0:
                val = (proc.stdout or "").strip()
                if val:
                    return val
        except Exception:
            pass
    return None


class _StripAuthOnCrossHostRedirect(urllib.request.HTTPRedirectHandler):
    """跨網域跳轉（如 GitHub API 轉址到預簽名下載網址）時移除 Authorization，避免 400/401。"""

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        new_req = super().redirect_request(req, fp, code, msg, headers, newurl)
        if new_req is not None and new_req.host != req.host:
            new_req.remove_header("Authorization")
            new_req.unredirected_hdrs.pop("Authorization", None)
        return new_req


def _do_update_frozen(base_dir=None, on_progress=None):
    """打包版：查 Releases 最新版，下載新 exe 並替換目前檔案（支援私人專案驗證與進度回報）。"""
    if on_progress:
        on_progress("⏳ 檢查中…", "⏳ 正在連線 GitHub 檢查最新版本…")
    token = _get_github_token(base_dir)
    api_headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": "land-report-generator-updater",
    }
    if token:
        api_headers["Authorization"] = f"Bearer {token}"

    ssl_ctx = ssl.create_default_context()
    req = urllib.request.Request(_RELEASES_API, headers=api_headers)
    try:
        with urllib.request.urlopen(req, timeout=30, context=ssl_ctx) as resp:
            release = json.load(resp)
    except urllib.error.HTTPError as e:
        if e.code in (401, 403, 404):
            if token:
                return "error", (f"無法取得最新版本（GitHub 回應 {e.code}）。\n"
                                 "請確認 GitHub 登入憑證仍有效且具備此私人專案讀取權限。")
            return "error", (f"找不到可下載的新版（GitHub 回應 {e.code}）。\n"
                             "目前專案是私人專案，需要 GitHub 登入權限才能下載更新檔。\n"
                             "請確認這台電腦已登入 gh（GitHub CLI），或在程式資料夾放置 github_token.txt。")
        return "error", f"檢查更新失敗（GitHub 回應 {e.code}），請稍後再試。"
    except Exception as e:
        return "error", f"連不上 GitHub（{e}），請確認網路正常後再試一次。"

    latest = _parse_release_tag(release.get("tag_name", ""))
    if latest is None:
        return "error", "最新版版本資訊格式不正確，請聯絡管理者。"
    cur = _current_version()
    if latest <= cur:
        cur_ver = ".".join(str(x) for x in cur[0])
        return "latest", f"目前已經是最新版（v{cur_ver} build {cur[1]}），不用更新。"

    asset = next((a for a in release.get("assets", []) if a.get("name") == _ASSET_NAME), None)
    if not asset:
        return "error", "最新版沒有附上 .exe 更新檔，請聯絡管理者。"

    exe_path = os.path.abspath(sys.executable)
    new_path = exe_path + ".new"
    old_path = exe_path + ".old"
    try:
        if token and asset.get("url"):
            # 私人專案附件需透過 API asset URL + octet-stream 下載，跨網域轉址時移除 Authorization
            dl_req = urllib.request.Request(
                asset["url"],
                headers={
                    "Accept": "application/octet-stream",
                    "Authorization": f"Bearer {token}",
                    "User-Agent": "land-report-generator-updater",
                },
            )
            opener = urllib.request.build_opener(
                _StripAuthOnCrossHostRedirect,
                urllib.request.HTTPSHandler(context=ssl_ctx),
            )
            resp_cm = opener.open(dl_req, timeout=300)
        else:
            dl_req = urllib.request.Request(
                asset["browser_download_url"],
                headers={"User-Agent": "land-report-generator-updater"},
            )
            resp_cm = urllib.request.urlopen(dl_req, timeout=300, context=ssl_ctx)

        if on_progress:
            on_progress("⬇️ 下載中 0%", "⬇️ 發現新版本，正在下載更新檔…")

        total_size = int(asset.get("size") or 0)
        downloaded = 0
        last_pct = -1
        with resp_cm as resp, open(new_path, "wb") as f:
            if not total_size:
                try:
                    total_size = int(resp.headers.get("Content-Length") or 0)
                except Exception:
                    total_size = 0
            while True:
                chunk = resp.read(1024 * 256)
                if not chunk:
                    break
                f.write(chunk)
                downloaded += len(chunk)
                if on_progress and total_size > 0:
                    pct = min(100, int(downloaded * 100 / total_size))
                    if pct >= last_pct + 3 or pct == 100:
                        last_pct = pct
                        mb_done = downloaded / (1024 * 1024)
                        mb_total = total_size / (1024 * 1024)
                        on_progress(
                            f"⬇️ 下載中 {pct}%",
                            f"⬇️ 正在下載新版本（{pct}%，{mb_done:.1f} / {mb_total:.1f} MB）…",
                        )

        if os.path.getsize(new_path) < 1024 * 1024:
            raise IOError("下載的檔案太小，可能下載不完整")
        if on_progress:
            on_progress("⚙️ 套用中…", "⚙️ 正在套用新版本並準備自動重啟…")
        # Windows 允許把執行中的 exe 改名，再把新版放到原位置
        if os.path.exists(old_path):
            os.remove(old_path)
        os.replace(exe_path, old_path)
        try:
            os.replace(new_path, exe_path)
        except Exception:
            os.replace(old_path, exe_path)  # 還原舊版
            raise
    except urllib.error.HTTPError as e:
        return "error", (f"下載新版失敗（GitHub 回應 {e.code}）。\n"
                         "私人專案需要 GitHub 權限才能下載，請確認 gh 登入狀態或 github_token.txt。")
    except Exception as e:
        try:
            if os.path.exists(new_path):
                os.remove(new_path)
        except Exception:
            pass
        return "error", f"下載或替換新版失敗：{e}\n舊版未受影響，可繼續使用。"
    return "updated", "新版已下載完成！\n要立即重新啟動套用新版嗎？（目前填寫的內容會先自動存檔）"
