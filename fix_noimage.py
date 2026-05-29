#!/usr/bin/env python3
"""重跑被误标为'无图片'的行（增加等待时间，滚动触发懒加载）"""

import os, json, re, base64, time
from pathlib import Path
import requests
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

BASE_DIR = Path("/Users/shuiyue/data/快速标注")
EXCEL_FILE = BASE_DIR / "近30天用户发帖 2.xlsx"

API_URL = "https://oneapi-comate.baidu-int.com/v1/chat/completions"
API_KEY = "你的API_KEY（在 https://oneapi-comate.baidu-int.com/token 获取）"
API_MODEL = "gpt-5.4"

PROMPT = """你是一个二次元/明星/小说IP识别专家。请仔细分析这张图片，即使信息不完整也必须给出最佳判断：

1. IP识别：仔细观察图中角色的画风、服装、特征，判断属于哪个IP（动漫/游戏/小说/明星/VOCALOID等）。如果确实是原创角色(OC)或非IP内容，标注为"oc"。
2. 分类：判断图片内容是 cp（两人有亲密互动）/ 单人（只有一个主要人物）/ 群像（三人及以上）。
3. 角色名：列出图中出现的所有角色名字。不认识角色名时描述其特征。

严格按JSON回复：
{"ip": "最佳判断", "category": "cp/单人/群像", "characters": "角色名或特征描述"}"""

ORANGE_FILL = PatternFill(start_color="FFD700", end_color="FFD700", fill_type="solid")
SAVE_INTERVAL = 10


def fetch_images(browser, url):
    page = browser.new_page()
    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
        page.wait_for_timeout(4000)  # 多等一会儿
        # 滚动到底部触发懒加载
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(1500)
        # 滚回顶部
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(500)

        img_urls = []
        for img in page.query_selector_all("img"):
            src = img.get_attribute("src")
            if src and not re.search(r'(himg\.bdimg|wenku-cms|bdstatic|favicon|\.svg|cookie)', src.lower()):
                if re.search(r'\.(png|jpe?g|webp|gif|bmp)', src.lower()):
                    if src.startswith("//"):
                        src = "https:" + src
                    img_urls.append(src)

        return img_urls
    except Exception as e:
        print(f"    [警告] {e}")
        return []
    finally:
        page.close()


def call_api(data_url):
    headers = {"Authorization": f"Bearer {API_KEY}", "Content-Type": "application/json"}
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
    return resp.json()["choices"][0]["message"]["content"]


def main():
    os.chdir(BASE_DIR)
    wb = load_workbook(EXCEL_FILE)
    ws = wb["工作表1"]

    # 找出所有"无图片"的行
    rerun_rows = []
    for row in range(1201, 1801):
        if str(ws.cell(row=row, column=7).value or "").strip() == "无图片":
            rerun_rows.append(row)

    print(f"重跑 {len(rerun_rows)} 条'无图片'行")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)

        for idx, row_num in enumerate(rerun_rows):
            url = ws.cell(row=row_num, column=6).value
            print(f"[{idx + 1}/{len(rerun_rows)}] Row {row_num}: ", end="", flush=True)

            if not url:
                print("无链接")
                continue

            image_urls = fetch_images(browser, url)
            print(f"{len(image_urls)}张图", end="", flush=True)

            if not image_urls:
                print(" -> 确实无图")
                continue

            # 取第一张图识别
            img_url = image_urls[0]
            try:
                resp = requests.get(img_url, timeout=15)
                ext = "png" if "png" in resp.headers.get("Content-Type", "") else "jpeg"
                data_url = f"data:image/{ext};base64,{base64.b64encode(resp.content).decode()}"
            except Exception as e:
                print(f" 下载失败: {e}")
                continue

            for attempt in range(2):
                try:
                    text = call_api(data_url)
                    m = re.search(r'\{[^{}]*"ip"[^{}]*\}', text, re.DOTALL)
                    if m:
                        parsed = json.loads(m.group())
                        ip_val = parsed.get("ip", "").strip()
                        cat_val = parsed.get("category", "单人").strip()
                        char_val = parsed.get("characters", "").strip()

                        ws.cell(row=row_num, column=7).value = ip_val
                        ws.cell(row=row_num, column=8).value = cat_val
                        ws.cell(row=row_num, column=9).value = char_val
                        for col in [7, 8, 9]:
                            ws.cell(row=row_num, column=col).fill = ORANGE_FILL

                        print(f"-> IP={ip_val} | {cat_val} | {char_val}")
                        break
                except Exception as e:
                    if attempt < 1:
                        time.sleep(2)
                    else:
                        print(f" API失败: {str(e)[:50]}")

            if (idx + 1) % SAVE_INTERVAL == 0:
                wb.save(EXCEL_FILE)
                print(f"  [已保存] {idx + 1}/{len(rerun_rows)}")

        wb.save(EXCEL_FILE)
        browser.close()

    print(f"\n完成！金色标记 = 本次补识别")


if __name__ == "__main__":
    main()
