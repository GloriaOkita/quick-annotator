# 技术规范

## 运行环境

| 项目 | 版本/说明 |
|------|-----------|
| 操作系统 | macOS (Apple Silicon) |
| Python | 3.9 |
| 浏览器 | Chromium (Playwright) |

## 依赖库

| 库 | 用途 | 版本 |
|----|------|------|
| openpyxl | Excel读写 | 3.1.5 |
| playwright | 浏览器渲染、图片提取 | 1.60.0 |
| requests | HTTP请求（API调用、图片下载） | 内置 |

## API规范

### 端点
```
POST https://oneapi-comate.baidu-int.com/v1/chat/completions
```

### 认证
```
Authorization: Bearer 你的API_KEY（在 https://oneapi-comate.baidu-int.com/token 获取）
```

### 模型
```
gpt-5.4
```

### 请求格式（OpenAI Vision兼容）
```json
{
  "model": "gpt-5.4",
  "messages": [{
    "role": "user",
    "content": [
      {"type": "text", "text": "<prompt文本>"},
      {"type": "image_url", "image_url": {"url": "data:image/png;base64,<base64>"}}
    ]
  }],
  "max_tokens": 300
}
```

### 响应格式
```json
{
  "choices": [{
    "message": {
      "content": "{\"ip\": \"...\", \"category\": \"...\", \"characters\": \"...\", \"confidence\": \"...\"}"
    }
  }]
}
```

## 图片提取规则

### 内容图片CDN域名（白名单）
- `wenku-ai-flower.cdn.bcebos.com` — 帖子上传图片
- `bcebos.com` — 百度云存储图片

### 排除域名（黑名单）
- `himg.bdimg.com` — 用户头像
- `wenku-cms.cdn.bcebos.com` — UI占位图
- `bdstatic.com` — 静态资源
- `favicon` / `.svg` — 图标

## Excel操作规范

- 使用 `openpyxl` 非只读模式
- 写入前备份：在原文件同目录保留（直接修改原文件）
- 每10条保存一次，避免数据丢失
- 颜色标记使用 `PatternFill`

## 进度文件格式 (progress.json)

```json
{
  "last_processed_row": 1205,
  "total_processed": 15,
  "low_confidence_count": 2,
  "updated_at": "2026-05-28 10:30:00"
}
```
