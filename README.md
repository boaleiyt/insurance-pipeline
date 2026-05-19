# Insurance Document Pipeline

> 保险客户资料 OCR 提取 + 地址分类 + 归档的全自动管道
> 从海量非结构化保险文件（PPTX/WORD/JPG）到结构化 Excel + 按街道分类归档

## 项目背景

处理保险行业客户资料时的核心痛点：

- **海量非结构化文件**：几千份 PPTX/WORD/JPG，每份含投保人/被保人/险种/保费等 14 个字段
- **OCR 质量缺陷**：参数不当丢失 15% 文字，PaddleOCR 内存泄漏每 80 张 OOM
- **地址混乱**：173 个街道名需别名映射修正
- **数据安全**：批量操作需严格保护原始数据不丢失

## 架构

```
源文件(PPTX/WORD/JPG)
     ↓ Phase 1: 格式标准化
统一图片库 (全部 PNG)
     ↓ Phase 2: OCR 提取
14 字段提取结果.xlsx
     ↓ Phase 3: 地址分类
14 字段提取结果_已分类.xlsx
     ↓ Phase 4: 归档整理
按街道归类文件夹 + Excel 双输出
     ↓ Phase 5: 安全清理
清理原始文件（只删根级，不碰子目录）
```

## 5 阶段 Pipeline

| Phase | 脚本 | 功能 | 自动？ |
|-------|------|------|--------|
| 1 | `phase1_format_normalize.py` | PPTX/WORD 转 PNG 统一图片格式 | ✅ |
| 2 | `phase2_extract_14fields.py` | PaddleOCR 批量识别 + 14 字段提取 → Excel | ✅ |
| 3 | `phase3_address_classify.py` | 地址正则解析 + FALLBACK 别名表街道分类 | ✅ |
| 4 | `phase4_organize_folders.py` | 按"街道/客户名"建文件夹 + 复制归档 | ✅ |
| 5 | `phase5_cleanup.py` | 安全清理原始文件（只删根级） | ✅ |

一键执行：
```bash
python run_pipeline.py <输入目录> <输出目录>
```

## 核心技术要点

### OCR 参数优化
```python
# PaddleOCR 检测参数 — 关键优化
OCR_CONFIG = {
    'det_limit_side_len': 960,  # 默认 640，960 可防止大图截断丢失文字
    'rec_batch_num': 6,
    'use_angle_cls': False,     # 加快速度，不损失准确率
}
```

### 子进程隔离（解决内存泄漏）
PaddleOCR 每处理 80-100 张图内存飙升至 2GB+ 后 OOM。解决方案：每个子目录启动独立子进程，进程退出自动释放所有内存。

### FALLBACK 别名表（地址修正）
80+ 条街道别名映射，解决北京街道名同义问题：
- `大栅栏 → 大栅栏街道`
- `酒仙桥 → 酒仙桥街道`
- `和平里 → 和平里街道`

### 操作安全规范
1. **先复制再删除** — 删除前必须确认
2. **Phase 5 只扫根目录** — 不碰子目录已归档文件
3. **来源目录只读** — 原始数据目录禁止脚本修改

## 输出结构

```
输出根目录/
├── _统一图片库/          ← Phase 1 输出
│   ├── 客户A/
│   │   ├── page_01.png
│   │   └── page_02.png
│   └── 客户B/
│       └── page_01.png
├── _按街道归类/          ← Phase 4 输出
│   ├── 朝阳区XX街道/
│   │   ├── 客户A/
│   │   └── 客户B/
│   ├── 东城区XX街道/
│   └── 未归类/
├── 14字段提取结果.xlsx   ← Phase 2 输出
└── 14字段提取结果_已分类.xlsx  ← Phase 3 输出
```

## 运行日志示例

```
当前: 1315条, 1037个文件夹

📁 XX街道 (18个子目录)
  [9002] ⏭ 已录入
  [9005] ⏭ 已录入

[2026/05/06 13:01:59] ppocr WARNING: Since the angle classifier is not initialized
  ✓ 客户A | P0100000XXXXXX (1保单)

[2026/05/06 13:02:32] ppocr WARNING: Since the angle classifier is not initialized
  ✓ 客户B | P0100000XXXXXX (2保单)
```

## 前提条件

- Python 3.11+
- PaddleOCR / PaddlePaddle
- openpyxl

```bash
pip install paddlepaddle paddleocr openpyxl
```

## License

MIT
