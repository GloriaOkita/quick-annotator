#!/usr/bin/env python3
"""快速标注器 — Mac独立应用版
每位用户使用自己的百度员工API key"""

import os
import sys
import json
import re
import base64
import time
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from datetime import datetime

import requests
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# PyInstaller 打包后的 Chromium 路径
if getattr(sys, 'frozen', False):
    bundle_path = Path(sys._MEIPASS)
    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(bundle_path / "ms-playwright")
    os.environ["PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH"] = str(
        bundle_path / "ms-playwright/chromium-1223/chrome-mac-arm64/Google Chrome for Testing.app/Contents/MacOS/Google Chrome for Testing"
    )

# ============================================================
# 配置
# ============================================================

CONFIG_DIR = Path.home() / ".quick-annotator"
CONFIG_FILE = CONFIG_DIR / "config.json"

API_URL = "https://oneapi-comate.baidu-int.com/v1/chat/completions"
API_MODEL = "gpt-5.4"

PROMPT = """你是一个二次元/明星/小说IP识别专家。请仔细分析这张图片，即使信息不完整也必须给出最佳判断：

1. IP识别：仔细观察图中角色的画风、服装、特征，判断属于哪个IP（动漫/游戏/小说/明星/VOCALOID等）。如果确实是原创角色(OC)或非IP内容，标注为"oc"。
2. 分类：判断图片内容是 cp（两人有亲密互动）/ 单人（只有一个主要人物）/ 群像（三人及以上）。
3. 角色名：列出图中出现的所有角色名字。不认识角色名时描述其特征。

严格按JSON回复：
{"ip": "最佳判断", "category": "cp/单人/群像", "characters": "角色名或特征描述"}"""

YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
GREEN_FILL = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")

CONTENT_CDN = re.compile(r'(wenku-ai-flower|chengpian-publish)\.cdn\.bcebos\.com')


# ============================================================
# 配置管理
# ============================================================

def load_config():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE) as f:
            return json.load(f)
    return {}


def save_config(config):
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    with open(CONFIG_FILE, "w") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


# ============================================================
# 核心逻辑
# ============================================================

def is_content_image(url):
    if not url:
        return False
    if CONTENT_CDN.search(url):
        return True
    return bool(re.search(r'\.(png|jpe?g|webp|gif|bmp)(\?|$)', url.lower())) and \
           not re.search(r'(himg\.bdimg|wenku-cms|bdstatic|favicon|\.svg)', url.lower())


class Annotator:
    def __init__(self, api_key, log_callback=None, progress_callback=None):
        self.api_key = api_key
        self.log = log_callback or print
        self.progress = progress_callback or (lambda p, t: None)
        self._cancelled = False

    def cancel(self):
        self._cancelled = True

    def _fetch_images(self, browser, url):
        page = browser.new_page()
        try:
            page.goto(url, wait_until="networkidle", timeout=30000)
            page.wait_for_timeout(4000)
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            page.wait_for_timeout(1500)
            page.evaluate("window.scrollTo(0, 0)")
            page.wait_for_timeout(500)

            img_urls = []
            for img in page.query_selector_all("img"):
                src = img.get_attribute("src")
                if src and is_content_image(src):
                    if src.startswith("//"):
                        src = "https:" + src
                    img_urls.append(src)
            return img_urls
        except Exception as e:
            self.log(f"  [警告] 页面加载: {e}")
            return []
        finally:
            page.close()

    def _call_api(self, image_data_url):
        headers = {"Authorization": f"Bearer {self.api_key}", "Content-Type": "application/json"}
        payload = {
            "model": API_MODEL,
            "messages": [{
                "role": "user",
                "content": [
                    {"type": "text", "text": PROMPT},
                    {"type": "image_url", "image_url": {"url": image_data_url}},
                ],
            }],
            "max_tokens": 200,
        }
        resp = requests.post(API_URL, headers=headers, json=payload, timeout=90)
        resp.raise_for_status()
        return resp.json()["choices"][0]["message"]["content"]

    def _parse(self, text):
        text = text.strip()
        try:
            return json.loads(text)
        except:
            m = re.search(r'\{[^{}]*"ip"[^{}]*\}', text, re.DOTALL)
            if m:
                try:
                    return json.loads(m.group())
                except:
                    pass
        return None

    def run(self, excel_path, start_row, end_row):
        from playwright.sync_api import sync_playwright

        self.log(f"加载: {excel_path}")
        wb = load_workbook(excel_path)
        ws = wb.active

        total = end_row - start_row + 1
        processed = 0
        oc_count = 0
        ip_count = 0

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            self.log("浏览器已启动\n")

            try:
                for row_num in range(start_row, end_row + 1):
                    if self._cancelled:
                        self.log("\n用户取消")
                        break

                    url = ws.cell(row=row_num, column=6).value
                    existing_ip = str(ws.cell(row=row_num, column=7).value or "").strip()

                    if existing_ip and existing_ip not in ("不确定", "API失败", "无图片"):
                        processed += 1
                        self.progress(processed, total)
                        continue

                    self.log(f"[{processed + 1}/{total}] Row {row_num}: ", end="")

                    if not url:
                        ws.cell(row=row_num, column=7).value = "无链接"
                        processed += 1
                        self.progress(processed, total)
                        self.log("无链接")
                        continue

                    # 检查页面文本中的OC
                    page = browser.new_page()
                    try:
                        page.goto(url, wait_until="networkidle", timeout=30000)
                        page.wait_for_timeout(2000)
                        body_text = page.inner_text("body").lower()
                        is_oc = bool(re.search(r'\boc\b', body_text, re.IGNORECASE))
                    except:
                        is_oc = False
                    finally:
                        page.close()

                    if is_oc:
                        ws.cell(row=row_num, column=7).value = "oc"
                        ws.cell(row=row_num, column=8).value = "oc"
                        ws.cell(row=row_num, column=9).value = "oc"
                        oc_count += 1
                        processed += 1
                        self.progress(processed, total)
                        self.log("OC（帖子标注）")
                        continue

                    image_urls = self._fetch_images(browser, url)

                    if not image_urls:
                        ws.cell(row=row_num, column=7).value = "无图片"
                        ws.cell(row=row_num, column=8).value = ""
                        ws.cell(row=row_num, column=9).value = ""
                        processed += 1
                        self.progress(processed, total)
                        self.log("无图片")
                        continue

                    # 识别第一张图片
                    img_url = image_urls[0]
                    try:
                        resp = requests.get(img_url, timeout=15)
                        ext = "png" if "png" in resp.headers.get("Content-Type", "") else "jpeg"
                        data_url = f"data:image/{ext};base64,{base64.b64encode(resp.content).decode()}"
                    except Exception as e:
                        self.log(f"下载失败: {e}")
                        processed += 1
                        self.progress(processed, total)
                        continue

                    for attempt in range(2):
                        try:
                            text = self._call_api(data_url)
                            parsed = self._parse(text)
                            if parsed:
                                ip_val = parsed.get("ip", "").strip()
                                cat_val = parsed.get("category", "单人").strip()
                                char_val = parsed.get("characters", "").strip()

                                ws.cell(row=row_num, column=7).value = ip_val
                                ws.cell(row=row_num, column=8).value = cat_val
                                ws.cell(row=row_num, column=9).value = char_val

                                if ip_val.lower() == "oc":
                                    oc_count += 1
                                else:
                                    ip_count += 1

                                self.log(f"IP={ip_val} | {cat_val} | {char_val}")
                                break
                        except Exception as e:
                            if attempt < 1:
                                time.sleep(2)
                            else:
                                self.log(f"API失败: {str(e)[:60]}")
                                ws.cell(row=row_num, column=7).value = "API失败"

                    processed += 1
                    self.progress(processed, total)

                    if processed % 10 == 0:
                        wb.save(excel_path)

            except Exception as e:
                self.log(f"\n错误: {e}")
            finally:
                wb.save(excel_path)
                browser.close()

        self.log(f"\n完成！有效IP: {ip_count}, OC: {oc_count}")
        return True


# ============================================================
# GUI
# ============================================================

class AnnotatorApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("快速标注器")
        self.root.geometry("700x580")
        self.root.resizable(True, True)
        self.root.configure(bg="#f5f5f5")

        config = load_config()
        self.api_key = config.get("api_key", "")
        saved_start = config.get("last_start", 2)
        saved_end = config.get("last_end", 100)
        self.start_row = saved_start
        self.end_row = saved_end

        # 标题
        tk.Label(self.root, text="快速标注器", font=("Helvetica", 20, "bold"),
                 bg="#f5f5f5", fg="#333").pack(pady=(20, 5))
        tk.Label(self.root, text="自动识别论坛帖子图片 · 标注IP/分类/角色",
                 font=("Helvetica", 11), bg="#f5f5f5", fg="#666").pack(pady=(0, 20))

        main = tk.Frame(self.root, bg="#f5f5f5")
        main.pack(fill="both", expand=True, padx=30)

        # === API Key 状态行 ===
        key_frame = tk.Frame(main, bg="#f5f5f5")
        key_frame.pack(fill="x", pady=(0, 8))

        tk.Label(key_frame, text="API Key：", bg="#f5f5f5",
                 font=("Helvetica", 11, "bold"), fg="#333").pack(side="left")

        if self.api_key:
            masked = self.api_key[:8] + "..." + self.api_key[-4:] if len(self.api_key) > 15 else "已设置"
            self.key_status_var = tk.StringVar(value=f"已设置 ({masked})")
            self._key_status_fg = "#4CAF50"
            change_text = "更换"
        else:
            self.key_status_var = tk.StringVar(value="尚未设置")
            self._key_status_fg = "#E53935"
            change_text = "设置"

        self._key_status_label = tk.Label(key_frame, textvariable=self.key_status_var,
                                          bg="#f5f5f5", font=("Helvetica", 11), fg=self._key_status_fg)
        self._key_status_label.pack(side="left", padx=(5, 10))
        tk.Button(key_frame, text=change_text, command=self._show_key_dialog,
                  bg="#2196F3", fg="white", font=("Helvetica", 10), padx=10, pady=1).pack(side="left")

        # === 行范围状态行 ===
        range_status_frame = tk.Frame(main, bg="#f5f5f5")
        range_status_frame.pack(fill="x", pady=(0, 8))

        tk.Label(range_status_frame, text="处理范围：", bg="#f5f5f5",
                 font=("Helvetica", 11, "bold"), fg="#333").pack(side="left")

        self.range_status_var = tk.StringVar(value=f"第 {saved_start} 行 ~ 第 {saved_end} 行")
        tk.Label(range_status_frame, textvariable=self.range_status_var, bg="#f5f5f5",
                 font=("Helvetica", 11), fg="#333").pack(side="left", padx=(5, 10))
        tk.Button(range_status_frame, text="修改", command=self._show_range_dialog,
                  bg="#2196F3", fg="white", font=("Helvetica", 10), padx=10, pady=1).pack(side="left")

        # === 文件选择 ===
        file_frame = tk.LabelFrame(main, text="选择Excel文件",
                                   font=("Helvetica", 12, "bold"), bg="#f5f5f5", fg="#333")
        file_frame.pack(fill="x", pady=(0, 10))

        file_row = tk.Frame(file_frame, bg="#f5f5f5")
        file_row.pack(fill="x", padx=10, pady=10)

        self.file_var = tk.StringVar(value=config.get("last_file", ""))
        tk.Entry(file_row, textvariable=self.file_var, font=("Helvetica", 10), width=45).pack(
            side="left", fill="x", expand=True)
        tk.Button(file_row, text="选择文件", command=self._choose_file,
                  bg="#2196F3", fg="white", font=("Helvetica", 10), padx=12).pack(side="right", padx=(5, 0))

        # === 开始按钮 ===
        btn_frame = tk.Frame(main, bg="#f5f5f5")
        btn_frame.pack(fill="x", pady=(5, 10))

        self.start_btn = tk.Button(btn_frame, text="▶ 开始标注", command=self._start,
                                   bg="#FF5722", fg="white", font=("Helvetica", 13, "bold"),
                                   padx=30, pady=8)
        self.start_btn.pack(side="left")

        self.cancel_btn = tk.Button(btn_frame, text="取消", command=self._cancel,
                                    bg="#999", fg="white", font=("Helvetica", 11),
                                    padx=20, pady=5, state="disabled")
        self.cancel_btn.pack(side="left", padx=(10, 0))

        # === 进度条 ===
        tk.Label(main, text="进度:", bg="#f5f5f5", font=("Helvetica", 10), fg="#555").pack(anchor="w")
        self.progress_bar = ttk.Progressbar(main, mode="determinate", length=620)
        self.progress_bar.pack(fill="x", pady=(3, 5))

        self.status_var = tk.StringVar(value="就绪")
        tk.Label(main, textvariable=self.status_var, bg="#f5f5f5",
                 font=("Helvetica", 9), fg="#888").pack(anchor="w")

        # === 日志 ===
        log_frame = tk.LabelFrame(main, text="运行日志",
                                  font=("Helvetica", 11), bg="#f5f5f5", fg="#555")
        log_frame.pack(fill="both", expand=True, pady=(0, 10))

        self.log_text = tk.Text(log_frame, font=("Monaco", 9), wrap="word",
                                bg="#1e1e1e", fg="#d4d4d4", height=12)
        self.log_text.pack(fill="both", expand=True, padx=5, pady=5)

        scrollbar = tk.Scrollbar(self.log_text)
        scrollbar.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=self.log_text.yview)

        self.annotator = None
        self.thread = None

        # 首次使用：先弹 Key 弹窗，再弹范围弹窗
        if not self.api_key:
            self.root.after(300, self._show_key_dialog)

    # ================================================================
    # 弹窗1：API Key
    # ================================================================
    def _show_key_dialog(self):
        d = tk.Toplevel(self.root)
        d.title("设置 API Key")
        d.resizable(False, False)
        d.transient(self.root)
        d.grab_set()

        # 把所有内容放在一个 Frame 里，确保正常渲染
        bg_color = "#FFF8E1"
        outer = tk.Frame(d, bg=bg_color, padx=25, pady=20)
        outer.pack(fill="both", expand=True)

        tk.Label(outer, text="请输入你的 API Key",
                 font=("Helvetica", 16, "bold"), bg=bg_color, fg="#E65100").pack(pady=(0, 8))

        tk.Label(outer, text="API Key 是你使用工具的「账号钥匙」，以 sk- 开头。",
                 font=("Helvetica", 11), bg=bg_color, fg="#555").pack()

        tk.Label(outer, text="在浏览器打开以下网址即可获取：",
                 font=("Helvetica", 11), bg=bg_color, fg="#555").pack()

        tk.Label(outer, text="https://oneapi-comate.baidu-int.com/token",
                 font=("Helvetica", 11, "underline"), bg=bg_color, fg="#1565C0",
                 cursor="hand2").pack(pady=(2, 15))

        key_entry = tk.Entry(outer, font=("Monaco", 12), width=45, justify="center")
        key_entry.pack(fill="x", ipady=4)

        if self.api_key:
            key_entry.insert(0, self.api_key)
        else:
            key_entry.insert(0, "sk-...（粘贴到这里）")
            key_entry.config(fg="gray")
            def _clear(e):
                if key_entry.get() == "sk-...（粘贴到这里）":
                    key_entry.delete(0, "end")
                    key_entry.config(fg="black")
            key_entry.bind("<FocusIn>", _clear)

        key_entry.focus_set()
        key_entry.select_range(0, "end")

        btn_row = tk.Frame(outer, bg=bg_color)
        btn_row.pack(pady=(15, 0))

        def _do_save():
            key = key_entry.get().strip()
            if not key or key == "sk-...（粘贴到这里）":
                messagebox.showwarning("提示", "请先粘贴你的 API Key", parent=d)
                return
            if not key.startswith("sk-"):
                ok = messagebox.askyesno("确认", "API Key 一般以 sk- 开头，输入内容不太对。\n确定要用这个吗？", parent=d)
                if not ok:
                    return
            config = load_config()
            config["api_key"] = key
            save_config(config)
            self.api_key = key
            masked = key[:8] + "..." + key[-4:] if len(key) > 15 else "已设置"
            self.key_status_var.set(f"已设置 ({masked})")
            self._key_status_label.config(fg="#4CAF50")
            d.destroy()
            self.root.after(200, self._show_range_dialog)

        tk.Button(btn_row, text="保存", command=_do_save,
                  bg="#4CAF50", fg="white", font=("Helvetica", 12, "bold"),
                  padx=30, pady=5).pack(side="left", padx=5)
        tk.Button(btn_row, text="取消", command=d.destroy,
                  bg="#999", fg="white", font=("Helvetica", 12),
                  padx=20, pady=5).pack(side="left", padx=5)

        d.update_idletasks()
        w = max(d.winfo_reqwidth(), 520)
        h = max(d.winfo_reqheight(), 280)
        d.geometry(f"{w}x{h}")
        self._center_dialog(d)
        d.protocol("WM_DELETE_WINDOW", d.destroy)
        d.wait_window()

    # ================================================================
    # 弹窗2：处理范围
    # ================================================================
    def _show_range_dialog(self):
        d = tk.Toplevel(self.root)
        d.title("设置处理范围")
        d.resizable(False, False)
        d.transient(self.root)
        d.grab_set()

        bg_color = "#E3F2FD"
        outer = tk.Frame(d, bg=bg_color, padx=25, pady=20)
        outer.pack(fill="both", expand=True)

        tk.Label(outer, text="请设置处理范围",
                 font=("Helvetica", 16, "bold"), bg=bg_color, fg="#1565C0").pack(pady=(0, 5))

        tk.Label(outer, text="第 1 行是表头，数据从第 2 行开始",
                 font=("Helvetica", 10), bg=bg_color, fg="#888").pack(pady=(0, 15))

        # ( __ ) ~ ( __ )
        range_row = tk.Frame(outer, bg=bg_color)
        range_row.pack()

        tk.Label(range_row, text="(", font=("Helvetica", 26, "bold"),
                 bg=bg_color, fg="#333").pack(side="left")

        start_entry = tk.Entry(range_row, font=("Helvetica", 22, "bold"), width=5,
                               justify="center", bg="white", relief="solid", bd=1)
        start_entry.pack(side="left", ipady=5)
        start_entry.insert(0, str(self.start_row))

        tk.Label(range_row, text=")    ~    (", font=("Helvetica", 22, "bold"),
                 bg=bg_color, fg="#333").pack(side="left")

        end_entry = tk.Entry(range_row, font=("Helvetica", 22, "bold"), width=5,
                             justify="center", bg="white", relief="solid", bd=1)
        end_entry.pack(side="left", ipady=5)
        end_entry.insert(0, str(self.end_row))

        tk.Label(range_row, text=")", font=("Helvetica", 26, "bold"),
                 bg=bg_color, fg="#333").pack(side="left")

        tk.Label(outer, text="从第几行              到第几行",
                 font=("Helvetica", 9), bg=bg_color, fg="#888").pack(pady=(5, 15))

        start_entry.focus_set()
        start_entry.select_range(0, "end")

        btn_row = tk.Frame(outer, bg=bg_color)
        btn_row.pack()

        def _do_confirm():
            try:
                s = int(start_entry.get().strip())
                e = int(end_entry.get().strip())
            except ValueError:
                messagebox.showwarning("提示", "请输入数字，比如 2 和 600", parent=d)
                return
            if s > e:
                messagebox.showwarning("提示", "起始行不能大于结束行", parent=d)
                return
            if s < 2:
                messagebox.showwarning("提示", "起始行至少为 2，第 1 行是表头", parent=d)
                return

            self.start_row = s
            self.end_row = e
            self.range_status_var.set(f"第 {s} 行 ~ 第 {e} 行")
            config = load_config()
            config["last_start"] = s
            config["last_end"] = e
            save_config(config)
            d.destroy()

        tk.Button(btn_row, text="确认", command=_do_confirm,
                  bg="#4CAF50", fg="white", font=("Helvetica", 12, "bold"),
                  padx=30, pady=5).pack(side="left", padx=5)
        tk.Button(btn_row, text="取消", command=d.destroy,
                  bg="#999", fg="white", font=("Helvetica", 12),
                  padx=20, pady=5).pack(side="left", padx=5)

        d.update_idletasks()
        w = max(d.winfo_reqwidth(), 480)
        h = max(d.winfo_reqheight(), 260)
        d.geometry(f"{w}x{h}")
        self._center_dialog(d)
        d.protocol("WM_DELETE_WINDOW", d.destroy)
        d.wait_window()

    # ================================================================
    # 工具方法
    # ================================================================
    def _center_dialog(self, dialog):
        dialog.update_idletasks()
        w = dialog.winfo_width()
        h = dialog.winfo_height()
        x = self.root.winfo_x() + (self.root.winfo_width() - w) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - h) // 2
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")

    def _choose_file(self):
        path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if path:
            self.file_var.set(path)

    def _log(self, text, end="\n"):
        self.log_text.insert("end", text + end)
        self.log_text.see("end")
        self.root.update_idletasks()

    def _progress(self, current, total):
        self.progress_bar["value"] = current
        self.progress_bar["maximum"] = total
        self.status_var.set(f"{current}/{total}")
        self.root.update_idletasks()

    def _start(self):
        if not self.api_key:
            self._show_key_dialog()
            if not self.api_key:
                return

        api_key = self.api_key
        start_row = self.start_row
        end_row = self.end_row
        excel_path = self.file_var.get().strip()

        if not excel_path:
            messagebox.showerror("错误", "请选择Excel文件")
            return
        if not os.path.exists(excel_path):
            messagebox.showerror("错误", f"文件不存在:\n{excel_path}")
            return

        if start_row < 2:
            messagebox.showerror("错误", "起始行至少为2（第1行是表头）")
            return

        # 验证API Key
        self._log("验证API Key...")
        try:
            test_resp = requests.post(API_URL, headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json"
            }, json={
                "model": API_MODEL,
                "messages": [{"role": "user", "content": "hi"}],
                "max_tokens": 5
            }, timeout=15)
            if test_resp.status_code != 200:
                messagebox.showerror("错误", f"API Key 验证失败\n{test_resp.text[:200]}")
                return
        except Exception as e:
            messagebox.showerror("错误", f"无法连接API:\n{e}")
            return

        self._log("API Key 验证通过")

        # 保存设置
        config = load_config()
        config.update({
            "api_key": api_key,
            "last_file": excel_path,
            "last_start": start_row,
            "last_end": end_row,
        })
        save_config(config)

        # 启动
        self.log_text.delete("1.0", "end")
        self.start_btn.config(state="disabled")
        self.cancel_btn.config(state="normal")

        self.annotator = Annotator(
            api_key=api_key,
            log_callback=self._log,
            progress_callback=self._progress
        )

        self.thread = threading.Thread(
            target=lambda: self._run_done(self.annotator.run(excel_path, start_row, end_row)),
            daemon=True
        )
        self.thread.start()

    def _run_done(self, result):
        self.root.after(0, self._on_done)

    def _on_done(self):
        self.start_btn.config(state="normal")
        self.cancel_btn.config(state="disabled")
        self._log("\n处理完成！请打开Excel查看结果。")
        self.status_var.set("完成")
        messagebox.showinfo("完成", "标注完成！请打开Excel查看结果。")

    def _cancel(self):
        if self.annotator:
            self.annotator.cancel()
        self._log("\n正在取消...")

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = AnnotatorApp()
    app.run()
