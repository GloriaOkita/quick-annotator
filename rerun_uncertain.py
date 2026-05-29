#!/usr/bin/env python3
"""用激进prompt重跑所有不确定的行"""

import os, sys, json, re, base64, time
from datetime import datetime
from pathlib import Path
import requests
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

BASE_DIR = Path("/Users/shuiyue/data/快速标注")
EXCEL_FILE = BASE_DIR / "近30天用户发帖 2.xlsx"
SHEET_NAME = "工作表1"

API_URL = "https://oneapi-comate.baidu-int.com/v1/chat/completions"
API_KEY = "你的API_KEY（在 https://oneapi-comate.baidu-int.com/token 获取）"
API_MODEL = "gpt-5.4"

AGGRESSIVE_PROMPT = """你是一个二次元/明星/小说IP识别专家。请仔细分析这张图片，即使信息不完整也必须给出最佳判断：

1. IP识别：仔细观察图中角色的画风、服装、特征，判断属于哪个IP（动漫/游戏/小说/明星/VOCALOID等）。如果你不认识具体角色，根据画风推测可能的IP。如果确实是原创角色(OC)或非IP内容，请明确标注为"oc"或描述图片内容。
2. 分类：判断图片内容是 cp（两人有亲密互动）/ 单人（只有一个主要人物）/ 群像（三人及以上）。
3. 角色名：列出图中出现的所有角色名字。不认识角色名时描述其特征。

严格按JSON回复（不要markdown包裹）：
{"ip": "最佳判断", "category": "cp/单人/群像", "characters": "角色名或特征描述"}"""

GREEN_FILL = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
SAVE_INTERVAL = 10

CONTENT_CDN = re.compile(r'(wenku-ai-flower|chengpian-publish)\.cdn\.bcebos\.com')


def is_content_image(url):
    if not url:
        return False
    if CONTENT_CDN.search(url):
        return True
    return bool(re.search(r'\.(png|jpe?g|webp|gif|bmp)(\?|$)', url.lower())) and \
           not re.search(r'(himg\.bdimg|wenku-cms|bdstatic|favicon|\.svg)', url.lower())


def fetch_images(browser, url):
    page = browser.new_page()
    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
        page.wait_for_timeout(2000)
        img_urls = []
        for img in page.query_selector_all("img"):
            src = img.get_attribute("src")
            if src and is_content_image(src):
                if src.startswith("//"):
                    src = "https:" + src
                img_urls.append(src)
        return img_urls
    except Exception as e:
        print(f"    [警告] 页面加载失败: {e}")
        return []
    finally:
        page.close()


def call_api(image_data_url):
    headers = {"Authorization": f"Bearer {API_KEY}", "Content-Type": "application/json"}
    payload = {
        "model": API_MODEL,
        "messages": [{
            "role": "user",
            "content": [
                {"type": "text", "text": AGGRESSIVE_PROMPT},
                {"type": "image_url", "image_url": {"url": image_data_url}},
            ],
        }],
        "max_tokens": 200,
    }
    resp = requests.post(API_URL, headers=headers, json=payload, timeout=90)
    resp.raise_for_status()
    return resp.json()["choices"][0]["message"]["content"]


def parse_response(text):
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


def main():
    os.chdir(BASE_DIR)
    print("=" * 60)
    print("  激进Prompt重跑 — 不确定行")
    print("=" * 60)

    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    # 找出所有需要重跑的行
    rerun_rows = []
    for row in range(1201, 1801):
        ip_val = str(ws.cell(row=row, column=7).value or "").strip()
        if ip_val in ("不确定", "API失败"):
            rerun_rows.append(row)

    print(f"找到 {len(rerun_rows)} 行需要重跑")
    if not rerun_rows:
        print("没有需要重跑的行！")
        return

    # 删除旧的不确定sheet
    if "不确定-待复核" in wb.sheetnames:
        del wb["不确定-待复核"]

    processed = 0
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        print("浏览器已启动\n")

        try:
            for row_num in rerun_rows:
                url = ws.cell(row=row_num, column=6).value
                print(f"[{processed + 1}/{len(rerun_rows)}] Row {row_num}: ", end="", flush=True)

                if not url:
                    ws.cell(row=row_num, column=7).value = "无链接"
                    processed += 1
                    continue

                image_urls = fetch_images(browser, url)
                print(f"{len(image_urls)}张图 ", end="", flush=True)

                if not image_urls:
                    ws.cell(row=row_num, column=7).value = "无图片"
                    ws.cell(row=row_num, column=8).value = "不确定"
                    processed += 1
                    continue

                # 取第一张图识别
                img_url = image_urls[0]
                try:
                    resp = requests.get(img_url, timeout=15)
                    ext = "png" if "png" in resp.headers.get("Content-Type", "") else "jpeg"
                    data_url = f"data:image/{ext};base64,{base64.b64encode(resp.content).decode()}"
                except Exception as e:
                    print(f"下载失败: {e}")
                    processed += 1
                    continue

                # API调用（重试2次）
                for attempt in range(2):
                    try:
                        response_text = call_api(data_url)
                        parsed = parse_response(response_text)
                        if parsed:
                            ip_val = parsed.get("ip", "").strip()
                            cat_val = parsed.get("category", "单人").strip()
                            char_val = parsed.get("characters", "").strip()

                            ws.cell(row=row_num, column=7).value = ip_val
                            ws.cell(row=row_num, column=8).value = cat_val
                            ws.cell(row=row_num, column=9).value = char_val

                            # 绿色标记表示二次处理
                            for col in [7, 8, 9]:
                                ws.cell(row=row_num, column=col).fill = GREEN_FILL

                            print(f"-> IP={ip_val} | {cat_val} | {char_val}")
                            break
                    except Exception as e:
                        if attempt < 1:
                            time.sleep(2)
                        else:
                            print(f"API失败: {str(e)[:50]}")
                            ws.cell(row=row_num, column=7).value = "API失败(重试)"
                else:
                    ws.cell(row=row_num, column=7).value = "解析失败"

                processed += 1
                if processed % SAVE_INTERVAL == 0:
                    wb.save(EXCEL_FILE)
                    print(f"  [已保存] {processed}/{len(rerun_rows)}")

        except KeyboardInterrupt:
            print("\n用户中断")
        finally:
            wb.save(EXCEL_FILE)
            browser.close()
            print(f"\n完成！重跑 {processed} 行")
            print(f"绿色标记 = 二次处理的新结果")


if __name__ == "__main__":
    main()
