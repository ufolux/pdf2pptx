# pptx-utils

使用 `python-pptx` 实现两个功能：

1. 拆分一个 `.pptx` 为多个“每个只包含一页”的 `.pptx`
2. 将多个 `.pptx` 按文件名顺序拼接为一个大的 `.pptx`

## 环境要求

- Python 3.10+

## 安装

在 `pptx-utils` 目录下执行：

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

或安装为命令行工具：

```bash
pip install -e .
```

## 用法

### 1) 拆分 PPTX

```bash
python -m pptx_utils.cli split input.pptx -o ./split-output
```

输出示例：

- `split-output/input_001.pptx`
- `split-output/input_002.pptx`
- ...

### 2) 合并多个 PPTX

#### 方式 A：传入多个文件（默认会按文件名排序后再合并）

```bash
python -m pptx_utils.cli merge --inputs a.pptx b.pptx c.pptx -o merged.pptx
```

#### 方式 B：传入目录（读取目录下所有 `.pptx`，按文件名排序）

```bash
python -m pptx_utils.cli merge --input-dir ./split-output -o merged.pptx
```

#### 保持输入顺序（不排序）

```bash
python -m pptx_utils.cli merge --inputs c.pptx a.pptx b.pptx -o merged.pptx --keep-order
```

## 可执行命令（安装后）

如果你执行了 `pip install -e .`，可直接使用：

```bash
pptx-utils split input.pptx -o ./split-output
pptx-utils merge --input-dir ./split-output -o merged.pptx
```

## 说明

- 本项目通过复制 slide 中的 shape XML 来完成页面复制。
- 对复杂动画、某些嵌入对象、备注页、母版高级特性等场景，`python-pptx` 可能存在兼容限制（属于库本身限制）。
