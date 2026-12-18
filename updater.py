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


def _do_update(base_dir):
    """實際執行更新，回傳 (狀態, 訊息)。狀態：latest / updated / error。"""
    if getattr(sys, "frozen", False):
        return "error", "目前是打包好的執行檔版本，無法在程式內更新。\n請改用程式資料夾裡的「更新程式.bat」，或重新下載最新版。"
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


def _restart(base_dir):
    """關掉目前程式，再重新開啟 app.py。"""
    app_py = os.path.join(base_dir, "app.py")
    python = sys.executable
    # 用 pythonw 避免多跳一個黑色視窗（若存在）
    if os.name == "nt":
        pythonw = os.path.join(os.path.dirname(python), "pythonw.exe")
        if os.path.exists(pythonw):
            python = pythonw
    kwargs = {}
    if os.name == "nt":
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    subprocess.Popen([python, app_py], cwd=base_dir, **kwargs)


def check_for_updates(parent, base_dir, on_restart=None):
    """
    檢查更新入口（給 app.py 的按鈕呼叫）。
    parent：主視窗；base_dir：程式資料夾；
    on_restart：重新啟動前要先做的事（例如存檔），可省略。
    """
    # 避免重複點擊同時跑兩個更新
    if getattr(parent, "_updating", False):
        messagebox.showinfo("檢查更新", "正在檢查更新中，請稍候…", parent=parent)
        return
    parent._updating = True

    def worker():
        status, msg = _do_update(base_dir)

        def show_result():
            parent._updating = False
            if status == "latest":
                messagebox.showinfo("檢查更新", msg, parent=parent)
            elif status == "updated":
                if messagebox.askyesno("檢查更新", msg, parent=parent):
                    try:
                        if on_restart is not None:
                            on_restart()
                        _restart(base_dir)
                        parent.destroy()
                    except Exception as e:
                        messagebox.showerror(
                            "重新啟動失敗",
                            f"更新已完成，但自動重新啟動失敗：{e}\n請手動關閉程式後再重新開啟。",
                            parent=parent,
                        )
            else:
                messagebox.showerror("檢查更新", msg, parent=parent)

        # 對話框要在主執行緒顯示
        parent.after(0, show_result)

    threading.Thread(target=worker, daemon=True).start()
