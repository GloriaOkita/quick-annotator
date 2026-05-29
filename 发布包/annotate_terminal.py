#!/usr/bin/env python3
"""快速标注器 — 终端版（无GUI，稳定可靠）"""
import os, sys, json, re, base64, time
from pathlib import Path

import requests
from openpyxl import load_workbook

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

CONTENT_CDN = re.compile(r'(wenku-ai-flower|chengpian-publish)\.cdn\.bcebos\.com')


def load_config():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE) as f:
            return json.load(f)
    return {}


def save_config(config):
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    with open(CONFIG_FILE, "w") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


def is_content_image(url):
    if not url:
        return False
    if CONTENT_CDN.search(url):
        return True
    return bool(re.search(r'\.(png|jpe?g|webp|gif|bmp)(\?|$)', url.lower())) and \
           not re.search(r'(himg\.bdimg|wenku-cms|bdstatic|favicon|\.svg)', url.lower())


# ============================================================
# 核心逻辑
# ============================================================
class Annotator:
    def __init__(self, api_key):
        self.api_key = api_key
        self._cancelled = False

    def cancel(self):
        self._cancelled = True

    def run(self, excel_path, start_row, end_row):
        from playwright.sync_api import sync_playwright

        print(f"\n加载: {excel_path}")
        wb = load_workbook(excel_path)
        ws = wb.active
        total = end_row - start_row + 1
        processed = 0
        oc_count = 0
        ip_count = 0

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            print("浏览器已启动\n")

            try:
                for row_num in range(start_row, end_row + 1):
                    if self._cancelled:
                        print("\n用户取消")
                        break

                    url = ws.cell(row=row_num, column=6).value
                    existing_ip = str(ws.cell(row=row_num, column=7).value or "").strip()

                    if existing_ip and existing_ip not in ("不确定", "API失败", "无图片"):
                        processed += 1
                        self._progress(processed, total)
                        continue

                    status = f"[{processed + 1}/{total}] 第{row_num}行: "

                    if not url:
                        ws.cell(row=row_num, column=7).value = "无链接"
                        processed += 1
                        self._progress(processed, total)
                        print(status + "无链接")
                        continue

                    # OC检测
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
                        self._progress(processed, total)
                        print(status + "OC（帖子标注）")
                        continue

                    # 提取图片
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
                    except Exception as e:
                        print(status + f"[警告] {e}")
                        img_urls = []
                    finally:
                        page.close()

                    if not img_urls:
                        ws.cell(row=row_num, column=7).value = "无图片"
                        ws.cell(row=row_num, column=8).value = ""
                        ws.cell(row=row_num, column=9).value = ""
                        processed += 1
                        self._progress(processed, total)
                        print(status + "无图片")
                        continue

                    # 下载并识别第一张图
                    img_url = img_urls[0]
                    try:
                        resp = requests.get(img_url, timeout=15)
                        ext = "png" if "png" in resp.headers.get("Content-Type", "") else "jpeg"
                        data_url = f"data:image/{ext};base64,{base64.b64encode(resp.content).decode()}"
                    except Exception as e:
                        print(status + f"下载失败: {e}")
                        processed += 1
                        self._progress(processed, total)
                        continue

                    for attempt in range(2):
                        try:
                            headers = {"Authorization": f"Bearer {self.api_key}", "Content-Type": "application/json"}
                            payload = {
                                "model": API_MODEL,
                                "messages": [{
                                    "role": "user",
                                    "content": [
                                        {"type": "text", "text": PROMPT},
                                        {"type": "image_url", "image_url": {"url": data_url}},
                                    ],
                                }],
                                "max_tokens": 200,
                            }
                            resp = requests.post(API_URL, headers=headers, json=payload, timeout=90)
                            resp.raise_for_status()
                            text = resp.json()["choices"][0]["message"]["content"]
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

                                print(status + f"IP={ip_val} | {cat_val} | {char_val}")
                                break
                        except Exception as e:
                            if attempt < 1:
                                time.sleep(2)
                            else:
                                print(status + f"API失败: {str(e)[:60]}")
                                ws.cell(row=row_num, column=7).value = "API失败"

                    processed += 1
                    self._progress(processed, total)

                    if processed % 10 == 0:
                        wb.save(excel_path)

            except Exception as e:
                print(f"\n错误: {e}")
            finally:
                wb.save(excel_path)
                browser.close()

        print(f"\n===== 完成 =====")
        print(f"  有效IP: {ip_count}")
        print(f"  OC: {oc_count}")
        print(f"  总计: {processed}")
        return True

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

    def _progress(self, current, total):
        pct = current * 100 // total
        bar = "█" * (pct // 4) + "░" * (25 - pct // 4)
        print(f"  进度: [{bar}] {pct}% ({current}/{total})", end="\r")


# ============================================================
# 终端交互
# ============================================================
def main():
    print("=" * 50)
    print("  快速标注器")
    print("  自动识别论坛帖子图片 · 标注IP/分类/角色")
    print("=" * 50)
    print()

    config = load_config()

    # --- API Key ---
    saved_key = config.get("api_key", "")
    if saved_key:
        masked = saved_key[:8] + "..." + saved_key[-4:]
        print(f"API Key：已保存 ({masked})")
        use_saved = input("使用已保存的Key？(直接回车=是 / 输入n更换): ").strip().lower()
        if use_saved == "n":
            saved_key = ""
        else:
            api_key = saved_key

    if not saved_key:
        print()
        print("请粘贴你的 API Key（以 sk- 开头）")
        print("获取地址：https://oneapi-comate.baidu-int.com/token")
        print("（需要连公司 VPN 才能打开）")
        print()
        api_key = input("API Key: ").strip()

        while not api_key or not api_key.startswith("sk-"):
            if not api_key:
                print("Key 不能为空，请重新粘贴：")
            else:
                print("Key 一般以 sk- 开头，你输入的似乎不对。")
                ok = input("确定使用这个吗？(y=确定 / 直接回车重新输入): ").strip().lower()
                if ok == "y":
                    break
            api_key = input("API Key: ").strip()

        config["api_key"] = api_key
        save_config(config)
        print("Key 已保存。\n")

    # --- 文件 ---
    last_file = config.get("last_file", "")
    if last_file and os.path.exists(last_file):
        print(f"\n上次使用的文件: {last_file}")
        use_last = input("使用上次的文件？(直接回车=是 / 输入n选择新文件): ").strip().lower()
        if use_last == "n":
            last_file = ""

    if not last_file:
        print("\n请输入Excel文件的完整路径：")
        print("（可以把文件从访达直接拖到终端窗口里）")
        file_path = input("文件路径: ").strip().strip("'").strip('"').strip()
        while not file_path or not os.path.exists(file_path):
            if file_path:
                print(f"文件不存在: {file_path}")
            file_path = input("文件路径: ").strip().strip("'").strip('"').strip()
    else:
        file_path = last_file

    # --- 行范围 ---
    last_start = config.get("last_start", 2)
    last_end = config.get("last_end", 100)

    print(f"\n请设置处理范围（第1行是表头，数据从第2行开始）")
    print(f"上次设置：第 {last_start} 行 ～ 第 {last_end} 行")
    use_last = input("使用上次的范围？(直接回车=是 / 输入n修改): ").strip().lower()

    if use_last == "n":
        try:
            start_row = int(input("从第几行开始？").strip())
        except ValueError:
            start_row = last_start
            print(f"输入无效，使用上次的值: {start_row}")

        try:
            end_row = int(input("到第几行结束？").strip())
        except ValueError:
            end_row = last_end
            print(f"输入无效，使用上次的值: {end_row}")
    else:
        start_row = last_start
        end_row = last_end

    if start_row < 2:
        start_row = 2
        print("起始行已自动调整为 2")
    if start_row > end_row:
        print("起始行大于结束行，已自动交换")
        start_row, end_row = end_row, start_row

    # --- 保存并开始 ---
    config["last_file"] = file_path
    config["last_start"] = start_row
    config["last_end"] = end_row
    save_config(config)

    print(f"\n准备处理:")
    print(f"  文件: {os.path.basename(file_path)}")
    print(f"  范围: 第 {start_row} 行 ~ 第 {end_row} 行")
    print(f"  共 {end_row - start_row + 1} 条")
    print()

    input("按回车开始处理...")

    # 验证 API
    print("验证 API Key...")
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
            print(f"API Key 验证失败！{test_resp.text[:200]}")
            return
    except Exception as e:
        print(f"无法连接 API: {e}")
        print("请确认已连接公司 VPN")
        return

    print("API Key 验证通过！开始处理...\n")

    annotator = Annotator(api_key=api_key)
    annotator.run(file_path, start_row, end_row)

    print("\n处理完成！可以打开 Excel 查看结果了。")


if __name__ == "__main__":
    main()
