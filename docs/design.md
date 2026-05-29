# 设计规范

## 架构设计

```
annotate.py (主入口)
├── ExcelHandler      — Excel读写、进度管理
├── PageFetcher       — Playwright页面渲染、图片提取
├── ImageAnnotator    — API调用、结果解析
└── ProgressManager   — 进度记录、断点续跑
```

## 模块职责

### ExcelHandler
- `load_workbook(path)` — 加载Excel
- `get_rows(start, end)` — 获取待处理行
- `write_result(row, ip, category, characters)` — 写入结果
- `mark_uncertain(row, color)` — 颜色标记
- `add_uncertain_sheet(row_data)` — 添加到不确定sheet
- `save()` — 保存文件

### PageFetcher
- `fetch_images(url)` — 打开帖子，返回内容图片URL列表
- `download_image(url)` — 下载图片，返回bytes
- `is_content_image(url)` — 判断是否为内容图片

### ImageAnnotator
- `annotate(image_bytes)` — 发送图片给API，返回解析结果
- `parse_response(text)` — 解析JSON回复
- `validate_result(result)` — 校验结果格式

### ProgressManager
- `load_progress()` — 读取进度文件
- `save_progress(data)` — 写入进度文件
- `get_next_row()` — 获取下一个待处理行

## 数据流

```
Excel row → PageFetcher.fetch_images(url)
  → [img_url1, img_url2, ...]
  → PageFetcher.download_image(each)
  → ImageAnnotator.annotate(image_bytes)
  → {"ip": "...", "category": "...", "characters": "...", "confidence": "..."}
  → ExcelHandler.write_result(row, ...)
  → ExcelHandler.save() (every 10 rows)
```

## 错误处理策略

| 错误类型 | 处理方式 |
|----------|----------|
| 链接打不开 | 跳过该行，IP填"链接失效" |
| 帖子无图片 | 跳过该行，IP填"无图片" |
| API超时 | 重试3次，仍失败则跳过，记录日志 |
| API返回非JSON | 重试1次，仍失败则标记为low confidence |
| Excel写入失败 | 立即保存当前进度，报错退出 |

## 性能考虑

- 单线程顺序处理（避免API并发限制）
- 每行预估耗时：页面加载(5s) + 图片下载(2s) + API调用(5s) ≈ 12秒
- 600行 × 12秒 ≈ 2小时
- Playwright browser 复用，不每行重新启动
