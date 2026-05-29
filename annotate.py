#!/usr/bin/env python3
"""快速标注器 — 自动识别论坛帖子图片并标注IP信息"""

import os
import sys
import json
import re
import time
import base64
import traceback
from datetime import datetime
from pathlib import Path

import requests
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

# ============================================================
# 配置
# ============================================================

BASE_DIR = Path("/Users/shuiyue/data/快速标注")
EXCEL_FILE = BASE_DIR / "近30天用户发帖 2.xlsx"
PROGRESS_FILE = BASE_DIR / "progress.json"
SHEET_NAME = "工作表1"
UNCERTAIN_SHEET = "不确定-待复核"

START_ROW = 1201
END_ROW = 1800

API_URL = "https://oneapi-comate.baidu-int.com/v1/chat/completions"
API_KEY = "你的API_KEY（在 https://oneapi-comate.baidu-int.com/token 获取）"
API_MODEL = "gpt-5.4"

SAVE_INTERVAL = 10  # 每处理多少条保存一次
API_TIMEOUT = 60     # API调用超时（秒）
PAGE_TIMEOUT = 30000  # 页面加载超时（毫秒）

# 内容图片CDN白名单
CONTENT_CDN_PATTERNS = [
    r"wenku-ai-flower\.cdn\.bcebos\.com",
    r"bcebos\.com/upload",
]

# 非内容图片黑名单
UI_PATTERNS = [
    r"himg\.bdimg\.com",      # 头像
    r"wenku-cms\.cdn",         # UI占位图
    r"bdstatic\.com",          # 静态资源
    r"favicon",
    r"\.svg(\?|$)",
    r"chengpian-noLogin",
]

# 颜色标记
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
BLUE_FILL = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")

# Prompt模板
PROMPT_TEMPLATE = """你是一个二次元/明星/小说IP识别助手。请分析这张图片：

1. 判断图片属于哪个IP（动漫/游戏/明星/小说等）。如果完全无法判断，ip填"不确定"
2. 判断内容是：cp（CP向，两人有亲密互动）/ 单人（只有一个人物）/ 群像（三人及以上或多人但非CP）。如果难以判断，category填"不确定"
3. 列出图中出现的与该IP相关的所有角色名（逗号分隔）。如果不认识角色，characters填"不认识"

请严格按以下JSON格式回复（不要加任何额外内容，不要用markdown代码块包裹）：
{"ip": "IP名称", "category": "cp/单人/群像", "characters": "角色1,角色2", "confidence": "high/medium/low"}"""


# ============================================================
# 进度管理
# ============================================================

def load_progress():
    """加载进度文件"""
    if PROGRESS_FILE.exists():
        with open(PROGRESS_FILE, "r") as f:
            return json.load(f)
    return {"last_processed_row": START_ROW - 1, "total_processed": 0, "low_confidence_count": 0}


def save_progress(data):
    """保存进度"""
    data["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(PROGRESS_FILE, "w") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# ============================================================
# 图片过滤
# ============================================================

def is_content_image(url):
    """判断URL是否为帖子内容图片（过滤头像、UI等）"""
    if not url:
        return False
    url_lower = url.lower()
    # 先检查UI/头像黑名单
    for pattern in UI_PATTERNS:
        if re.search(pattern, url_lower):
            return False
    # 再检查内容CDN白名单
    for pattern in CONTENT_CDN_PATTERNS:
        if re.search(pattern, url_lower):
            return True
    # 其他普通图片URL也接受（.png, .jpg, .jpeg, .webp, .gif）
    if re.search(r'\.(png|jpe?g|webp|gif|bmp)(\?|$)', url_lower):
        return True
    return False


# ============================================================
# 页面渲染与图片提取
# ============================================================

def fetch_page_info(browser, url):
    """用Playwright打开帖子，提取内容图片URL列表和页面文本，检测是否为OC"""
    page = browser.new_page()
    try:
        page.goto(url, wait_until="networkidle", timeout=PAGE_TIMEOUT)
        page.wait_for_timeout(2000)  # 额外等待懒加载图片

        # 获取页面文本，检测OC
        body_text = page.inner_text("body").lower()
        is_oc = bool(re.search(r'\boc\b', body_text, re.IGNORECASE))

        img_elements = page.query_selector_all("img")
        image_urls = []
        for img in img_elements:
            src = img.get_attribute("src")
            if src and is_content_image(src):
                if src.startswith("//"):
                    src = "https:" + src
                image_urls.append(src)

        return image_urls, is_oc
    except PlaywrightTimeout:
        print(f"  [警告] 页面加载超时: {url}")
        return [], False
    except Exception as e:
        print(f"  [错误] 页面渲染失败: {e}")
        return [], False
    finally:
        page.close()


# ============================================================
# 图片下载
# ============================================================

def download_image(url):
    """下载图片并转为base64"""
    resp = requests.get(url, timeout=15)
    resp.raise_for_status()
    content_type = resp.headers.get("Content-Type", "image/png")
    ext = "png" if "png" in content_type else "jpeg"
    b64 = base64.b64encode(resp.content).decode()
    return f"data:image/{ext};base64,{b64}", len(resp.content)


# ============================================================
# API调用与结果解析
# ============================================================

def call_api(image_data_url):
    """调用gpt-5.4 API识别图片"""
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json",
    }
    payload = {
        "model": API_MODEL,
        "messages": [{
            "role": "user",
            "content": [
                {"type": "text", "text": PROMPT_TEMPLATE},
                {"type": "image_url", "image_url": {"url": image_data_url}},
            ],
        }],
        "max_tokens": 300,
    }

    resp = requests.post(API_URL, headers=headers, json=payload, timeout=API_TIMEOUT)
    resp.raise_for_status()
    result = resp.json()
    content = result["choices"][0]["message"]["content"]
    return content


def parse_response(text):
    """解析API返回的JSON"""
    # 尝试直接解析
    text = text.strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass

    # 尝试提取JSON块（去掉可能的markdown包裹）
    json_match = re.search(r'\{[^{}]*"ip"[^{}]*\}', text, re.DOTALL)
    if json_match:
        try:
            return json.loads(json_match.group())
        except json.JSONDecodeError:
            pass

    # 解析失败
    return None


def annotate_images(image_urls):
    """
    对帖子中的所有内容图片进行识别。
    如果有多张图，分别识别后合并结果。
    """
    if not image_urls:
        return {"ip": "无图片", "category": "不确定", "characters": "", "confidence": "low"}

    all_results = []
    for img_url in image_urls:
        try:
            data_url, size = download_image(img_url)
            print(f"    图片: {img_url[:80]}... ({size // 1024}KB)")

            # 重试逻辑
            for attempt in range(3):
                try:
                    response_text = call_api(data_url)
                    parsed = parse_response(response_text)
                    if parsed and "ip" in parsed:
                        all_results.append(parsed)
                        break
                    else:
                        print(f"    解析失败 (attempt {attempt + 1}): {response_text[:100]}")
                        if attempt < 2:
                            time.sleep(2)
                except Exception as e:
                    print(f"    API调用失败 (attempt {attempt + 1}): {e}")
                    if attempt < 2:
                        time.sleep(3)
            else:
                all_results.append({"ip": "API失败", "category": "不确定", "characters": "", "confidence": "low"})

        except Exception as e:
            print(f"    图片下载失败: {e}")
            all_results.append({"ip": "图片下载失败", "category": "不确定", "characters": "", "confidence": "low"})

    # 合并多图结果
    return merge_results(all_results)


def merge_results(results):
    """合并同一帖子的多张图片识别结果"""
    if len(results) == 1:
        return results[0]

    # 取置信度最高的结果
    confidence_order = {"high": 3, "medium": 2, "low": 1}
    best = max(results, key=lambda r: confidence_order.get(r.get("confidence", "low"), 0))

    # 合并所有角色（去重）
    all_chars = set()
    for r in results:
        chars = r.get("characters", "")
        if chars and chars != "不认识":
            for c in chars.split(","):
                c = c.strip()
                if c:
                    all_chars.add(c)
    if all_chars:
        best["characters"] = ",".join(sorted(all_chars))

    # 如果有多个不同的IP，标记为低置信度
    unique_ips = set(r.get("ip", "") for r in results if r.get("ip") not in ("", "不确定", "API失败"))
    if len(unique_ips) > 1:
        best["confidence"] = "low"
        best["ip"] = " / ".join(unique_ips)

    return best


# ============================================================
# Excel操作
# ============================================================

def get_uncertain_sheet(wb):
    """获取或创建不确定sheet"""
    if UNCERTAIN_SHEET in wb.sheetnames:
        return wb[UNCERTAIN_SHEET]
    ws = wb.create_sheet(UNCERTAIN_SHEET)
    # 写入表头
    headers = ["原行号", "时间", "nid", "链接", "ip", "单人 or cp", "角色", "置信度", "备注"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    return ws


def process_excel(start_row, end_row, progress):
    """主处理流程"""
    print(f"加载 Excel: {EXCEL_FILE}")
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]
    uncertain_ws = get_uncertain_sheet(wb)

    # 确定起始行
    current_row = max(start_row, progress["last_processed_row"] + 1)
    if current_row > start_row:
        print(f"从上次中断处继续: 第{current_row}行")
    if current_row > end_row:
        print("所有行已处理完毕！")
        return

    total = end_row - start_row + 1
    processed = progress["total_processed"]

    print(f"处理范围: 第{start_row}-{end_row}行 (共{total}条)")
    print(f"本次从第{current_row}行开始，预计还需处理{end_row - current_row + 1}条")
    print("=" * 60)

    # 启动浏览器（复用）
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        print("浏览器已启动\n")

        try:
            for row_num in range(current_row, end_row + 1):
                print(f"[{processed + 1}/{total}] Row {row_num}: ", end="", flush=True)

                # 读取当前行数据
                link_cell = ws.cell(row=row_num, column=6)  # F列：链接
                ip_cell = ws.cell(row=row_num, column=7)     # G列：ip
                cat_cell = ws.cell(row=row_num, column=8)    # H列：单人 or cp
                char_cell = ws.cell(row=row_num, column=9)   # I列：角色

                url = link_cell.value

                # 跳过已填行
                if ip_cell.value and str(ip_cell.value).strip():
                    print(f"已标注 (ip={ip_cell.value})，跳过")
                    processed += 1
                    continue

                if not url:
                    print("无链接，跳过")
                    ip_cell.value = "无链接"
                    cat_cell.value = "不确定"
                    processed += 1
                    progress["total_processed"] = processed
                    progress["last_processed_row"] = row_num
                    continue

                # Step 1: 加载页面并提取图片
                print(f"加载页面...", end="", flush=True)
                image_urls, is_oc = fetch_page_info(browser, url)

                # OC检测：帖子提到original character则直接标记
                if is_oc:
                    ip_cell.value = "oc"
                    cat_cell.value = "oc"
                    char_cell.value = "oc"
                    print(f"检测到OC，直接标记")
                    print(f"  -> IP: oc | 分类: oc | 角色: oc")
                    processed += 1
                    progress["total_processed"] = processed
                    progress["last_processed_row"] = row_num
                    if processed % SAVE_INTERVAL == 0:
                        wb.save(EXCEL_FILE)
                        save_progress(progress)
                        print(f"  [已保存] 进度: {processed}/{total}\n")
                    else:
                        print()
                    continue

                print(f"发现{len(image_urls)}张内容图片")

                if not image_urls:
                    ip_cell.value = "无图片"
                    cat_cell.value = "不确定"
                    char_cell.value = ""
                    add_to_uncertain(uncertain_ws, ws, row_num, "无图片", "不确定", "", "low", "帖子无内容图片")
                    print(f"  -> 结果: 无图片")
                else:
                    # Step 2: AI识别
                    print(f"  AI识别中...")
                    result = annotate_images(image_urls)

                    ip_val = result.get("ip", "不确定")
                    cat_val = result.get("category", "不确定")
                    char_val = result.get("characters", "")
                    conf = result.get("confidence", "low")

                    # Step 3: 写入Excel
                    ip_cell.value = ip_val
                    cat_cell.value = cat_val
                    char_cell.value = char_val

                    # 颜色标记
                    try:
                        if conf == "low":
                            for col in [7, 8, 9]:
                                ws.cell(row=row_num, column=col).fill = YELLOW_FILL
                            progress["low_confidence_count"] += 1
                            add_to_uncertain(uncertain_ws, ws, row_num, ip_val, cat_val, char_val, conf)
                        elif conf == "medium":
                            for col in [7, 8, 9]:
                                ws.cell(row=row_num, column=col).fill = BLUE_FILL
                    except Exception:
                        pass  # fill赋值失败不影响数据写入

                    print(f"  -> IP: {ip_val} | 分类: {cat_val} | 角色: {char_val} | 置信度: {conf}")

                processed += 1
                progress["total_processed"] = processed
                progress["last_processed_row"] = row_num

                # 定期保存
                if processed % SAVE_INTERVAL == 0:
                    wb.save(EXCEL_FILE)
                    save_progress(progress)
                    print(f"  [已保存] 进度: {processed}/{total}\n")
                else:
                    print()

        except KeyboardInterrupt:
            print("\n\n用户中断。正在保存进度...")
        except Exception as e:
            print(f"\n[严重错误] {e}")
            traceback.print_exc()
        finally:
            # 最终保存
            wb.save(EXCEL_FILE)
            save_progress(progress)
            browser.close()
            print(f"\n{'=' * 60}")
            print(f"已保存。共处理{processed}条，其中低置信度{progress['low_confidence_count']}条")
            print(f"下次从第{progress['last_processed_row'] + 1}行继续")


def add_to_uncertain(uncertain_ws, src_ws, row_num, ip_val, cat_val, char_val, conf, note=""):
    """将不确定行添加到不确定sheet"""
    next_row = uncertain_ws.max_row + 1
    time_val = src_ws.cell(row=row_num, column=1).value
    nid_val = src_ws.cell(row=row_num, column=2).value
    link_val = src_ws.cell(row=row_num, column=6).value

    # 格式化时间
    if isinstance(time_val, datetime):
        time_val = time_val.strftime("%Y-%m-%d %H:%M:%S")

    uncertain_ws.cell(row=next_row, column=1, value=row_num)
    uncertain_ws.cell(row=next_row, column=2, value=time_val)
    uncertain_ws.cell(row=next_row, column=3, value=nid_val)
    uncertain_ws.cell(row=next_row, column=4, value=link_val)
    uncertain_ws.cell(row=next_row, column=5, value=ip_val)
    uncertain_ws.cell(row=next_row, column=6, value=cat_val)
    uncertain_ws.cell(row=next_row, column=7, value=char_val)
    uncertain_ws.cell(row=next_row, column=8, value=conf)
    uncertain_ws.cell(row=next_row, column=9, value=note)


# ============================================================
# 主入口
# ============================================================

def main():
    os.chdir(BASE_DIR)

    print("=" * 60)
    print("  快速标注器 v1.0")
    print(f"  模型: {API_MODEL}")
    print(f"  范围: 第{START_ROW}-{END_ROW}行")
    print("=" * 60)

    # 运行前自动备份
    import shutil
    backup_path = BASE_DIR / f"近30天用户发帖_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    try:
        shutil.copy2(EXCEL_FILE, backup_path)
        print(f"  已备份: {backup_path.name}")
    except Exception as e:
        print(f"  [警告] 备份失败: {e}")

    progress = load_progress()
    print(f"  上次进度: 已处理{progress['total_processed']}条，最后行{progress['last_processed_row']}")
    print()

    process_excel(START_ROW, END_ROW, progress)


if __name__ == "__main__":
    main()
