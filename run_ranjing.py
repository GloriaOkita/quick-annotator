#!/usr/bin/env python3
"""为冉静处理 2107-2400 行，结果写入新 sheet「冉静」"""
import os, sys, json, re, base64, time, shutil
from pathlib import Path

import requests
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

API_URL = "https://oneapi-comate.baidu-int.com/v1/chat/completions"
API_MODEL = "gpt-5.4"
API_KEY = "你的API_KEY（在 https://oneapi-comate.baidu-int.com/token 获取）"

PROMPT = """你是一个二次元/明星/小说IP识别专家。请仔细分析这张图片，即使信息不完整也必须给出最佳判断：

1. IP识别：仔细观察图中角色的画风、服装、特征，判断属于哪个IP（动漫/游戏/小说/明星/VOCALOID等）。如果确实是原创角色(OC)或非IP内容，标注为"oc"。
2. 分类：判断图片内容是 cp（两人有亲密互动）/ 单人（只有一个主要人物）/ 群像（三人及以上）。
3. 角色名：列出图中出现的所有角色名字。不认识角色名时描述其特征。

严格按JSON回复：
{"ip": "最佳判断", "category": "cp/单人/群像", "characters": "角色名或特征描述"}"""

CONTENT_CDN = re.compile(r'(wenku-ai-flower|chengpian-publish)\.cdn\.bcebos\.com')

YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")


def is_content_image(url):
    if not url: return False
    if CONTENT_CDN.search(url): return True
    return bool(re.search(r'\.(png|jpe?g|webp|gif|bmp)(\?|$)', url.lower())) and \
           not re.search(r'(himg\.bdimg|wenku-cms|bdstatic|favicon|\.svg)', url.lower())


def main():
    excel_path = "/Users/shuiyue/data/快速标注/近30天用户发帖 2.xlsx"
    start_row, end_row = 2107, 2400

    # 备份
    backup = excel_path.replace(".xlsx", f"_backup_before_冉静_{int(time.time())}.xlsx")
    shutil.copy2(excel_path, backup)
    print(f"已备份: {os.path.basename(backup)}")

    wb = load_workbook(excel_path)
    ws = wb.active

    # 创建冉静 sheet
    if "冉静" in wb.sheetnames:
        del wb["冉静"]
    ranjing = wb.create_sheet("冉静")

    # 复制表头
    for col in range(1, ws.max_column + 1):
        ranjing.cell(row=1, column=col).value = ws.cell(row=1, column=col).value

    total = end_row - start_row + 1
    processed = 0
    oc_count = 0
    ip_count = 0

    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        print("浏览器已启动\n")

        try:
            for row_num in range(start_row, end_row + 1):
                url = ws.cell(row=row_num, column=6).value
                existing_ip = str(ws.cell(row=row_num, column=7).value or "").strip()

                if existing_ip and existing_ip not in ("不确定", "API失败", "无图片"):
                    processed += 1
                    pct = processed * 100 // total
                    print(f"  进度: [{pct}%] ({processed}/{total}) 跳过第{row_num}行(已有数据)", end="\r")
                    continue

                status = f"[{processed + 1}/{total}] 第{row_num}行: "
                print(status, end="")

                if not url:
                    ws.cell(row=row_num, column=7).value = "无链接"
                    processed += 1
                    print("无链接")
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
                    print("OC（帖子标注）")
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
                    print(f"[警告] {e}")
                    img_urls = []
                finally:
                    page.close()

                if not img_urls:
                    ws.cell(row=row_num, column=7).value = "无图片"
                    ws.cell(row=row_num, column=8).value = ""
                    ws.cell(row=row_num, column=9).value = ""
                    # 黄色标记
                    try:
                        ws.cell(row=row_num, column=7).fill = YELLOW_FILL
                    except:
                        pass
                    processed += 1
                    print("无图片")
                    continue

                # 下载图片
                img_url = img_urls[0]
                try:
                    resp = requests.get(img_url, timeout=15)
                    ext = "png" if "png" in resp.headers.get("Content-Type", "") else "jpeg"
                    data_url = f"data:image/{ext};base64,{base64.b64encode(resp.content).decode()}"
                except Exception as e:
                    print(f"下载失败: {e}")
                    processed += 1
                    continue

                # API识别
                for attempt in range(2):
                    try:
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
                        text = resp.json()["choices"][0]["message"]["content"]

                        m = re.search(r'\{[^{}]*"ip"[^{}]*\}', text.strip(), re.DOTALL)
                        if m:
                            parsed = json.loads(m.group())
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

                            print(f"IP={ip_val} | {cat_val} | {char_val}")
                            break
                    except Exception as e:
                        if attempt < 1:
                            time.sleep(2)
                        else:
                            print(f"API失败: {str(e)[:60]}")
                            ws.cell(row=row_num, column=7).value = "API失败"

                processed += 1

                # 每10条保存
                if processed % 10 == 0:
                    # 更新冉静sheet
                    _copy_to_ranjing(ws, ranjing, start_row, row_num)
                    wb.save(excel_path)
                    pct = processed * 100 // total
                    print(f"  进度: [{pct}%] ({processed}/{total})", end="\r\n")

        except Exception as e:
            print(f"\n错误: {e}")
        finally:
            _copy_to_ranjing(ws, ranjing, start_row, end_row)
            wb.save(excel_path)
            browser.close()

    print(f"\n===== 完成 =====")
    print(f"  有效IP: {ip_count}")
    print(f"  OC: {oc_count}")
    print(f"  总计: {processed}")
    print(f"  结果已写入「冉静」sheet")


def _copy_to_ranjing(ws, ranjing, start, end):
    """将处理范围内的行复制到冉静sheet"""
    for r in range(start, end + 1):
        ranjing_row = r - start + 2  # row 2 in ranjing sheet (row 1 is header)
        for c in range(1, ws.max_column + 1):
            ranjing.cell(row=ranjing_row, column=c).value = ws.cell(row=r, column=c).value


if __name__ == "__main__":
    main()
