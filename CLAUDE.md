# CLAUDE.md — 快速标注器项目指引

## 项目概述

这是一个自动化标注工具，读取Excel中的论坛帖子链接，使用AI视觉模型识别帖子图片中的IP信息，并将结果自动填回Excel。

## 工作目录

```
/Users/shuiyue/data/快速标注/
```

## 项目文档

所有规范文档位于 `docs/` 目录：

| 文件 | 内容 | 用途 |
|------|------|------|
| [docs/requirements.md](docs/requirements.md) | 需求规格 | 了解项目要实现什么功能 |
| [docs/tech-spec.md](docs/tech-spec.md) | 技术规范 | API格式、依赖库、数据结构 |
| [docs/design.md](docs/design.md) | 设计规范 | 模块架构、数据流、错误处理 |
| [docs/execution-steps.md](docs/execution-steps.md) | 执行步骤 | 如何运行、如何监控、故障排除 |

## 开发日志

每日开发日志位于 `devlogs/` 目录，按日期命名（如 `2026-05-28.md`）。

每天开始工作时先读取当日日志，了解前一天进度和待办事项。

## 核心文件

- `近30天用户发帖.xlsx` — 原始数据文件（约10MB，3000行）
- `annotate.py` — 主脚本入口
- `progress.json` — 进度文件（自动生成，用于断点续跑）

## 关键信息

- **API地址**: `https://oneapi-comate.baidu-int.com/v1/chat/completions`
- **API Key**: `你的API_KEY（在 https://oneapi-comate.baidu-int.com/token 获取）`
- **使用模型**: `gpt-5.4`（唯一支持识图的可用模型）
- **处理范围**: Excel第1201-1800行
- **目标列**: G列(ip)、H列(单人 or cp)、I列(角色)

## 工作准则

1. 优先阅读 docs/ 下的规范文件，理解项目全貌
2. 每次修改代码前先确认当前devlog，了解进度
3. 完成后更新devlog，记录完成事项和待办
4. Excel文件很大，测试时用小范围数据
5. API Key 是敏感信息，不要外泄
