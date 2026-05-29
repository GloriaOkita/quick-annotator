# 执行步骤

## 第1步：环境准备

```bash
pip3 install openpyxl playwright requests
python3 -m playwright install chromium
```

## 第2步：运行脚本

```bash
cd "/Users/shuiyue/data/快速标注"
python3 annotate.py
```

## 第3步：监控进度

脚本运行时会实时输出：
```
[1/600] Row 1201: 处理中...
  IP: 鬼灭之刃 | 分类: cp | 角色: 灶门炭治郎,灶门祢豆子 | 置信度: high
[2/600] Row 1202: 处理中...
  IP: 原神 | 分类: 单人 | 角色: 胡桃 | 置信度: medium
...
已保存进度 (15/600)
```

## 第4步：中断与续跑

- 按 Ctrl+C 安全中断
- 再次运行 `python3 annotate.py` 自动续跑

## 第5步：人工复核

- 打开Excel，切换到「不确定-待复核」sheet
- 逐条检查黄色标记的低置信度条目
- 手动修正后保存

## 故障排除

| 问题 | 解决方案 |
|------|----------|
| ModuleNotFoundError | `pip3 install <模块名>` |
| Playwright报错 | `python3 -m playwright install chromium` |
| API连接失败 | 确认VPN已连接 |
| Excel被占用 | 关闭Excel程序后重试 |
