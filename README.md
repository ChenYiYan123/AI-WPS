# LIMS 模板智能生成器

基于阿里云百炼平台大模型，结合 win32com 读取 WPS/Excel 表格，自动生成符合白码 LIMS 规范的数据录入模板。

## 功能特性

- **完整表格读取**：通过 `win32com.client` 读取当前打开的 WPS 表格/Excel 的所有信息
  - 单元格数据、地址
  - 背景颜色（十六进制）
  - 边框样式
  - 合并单元格

- **大模型智能分析**：利用阿里云百炼 Function Calling，让模型根据表格上下文：
  - 识别固定/可编辑/明细行单元格（按颜色区分）
  - 设置单元格命名和 `${}` 占位符

- **流式处理**：支持流式输出，实时显示模型生成过程

## 环境要求

- Windows 系统
- Python 3.8+
- 已安装 WPS 表格 或 Microsoft Excel
- 阿里云百炼 API Key

## 安装

```bash
pip install -r requirements.txt
```

## 配置

1. 复制 `.env.example` 为 `.env`
2. 在 `.env` 中填入你的阿里云百炼 API Key：

```
DASHSCOPE_API_KEY=sk-xxxxxxxx
```

API Key 获取：登录 [阿里云百炼控制台](https://bailian.console.aliyun.com/) → API-KEY 管理

## 使用方法

### 1. 准备工作

1. 打开 WPS 表格或 Excel
2. 打开空白模板文件（如 `模板原版.xlsx`）
3. 在表格中设计好布局：设置单元格颜色、填写标题和说明文字等

### 2. 运行生成器

```bash
python main.py
```

程序将：
1. 连接当前打开的 WPS/Excel 工作簿
2. 读取表格完整信息
3. 调用大模型分析并生成 LIMS 模板规则
4. 通过 Function Calling 自动写入占位符

### 3. 自定义提示词

可在代码中传入自定义 prompt：

```python
from lims_template_generator.lims_generator import LimsGenerator

gen = LimsGenerator()
for chunk in gen.generate_stream(
    prompt="请根据当前表格，将 A 列设为样本编号，B 列设为检测项目..."
):
    print(chunk, end="", flush=True)
```

## LIMS 模板规范（参考）

- **工作簿结构**：Sheet1（展示页）
- **颜色含义**：
  - `#00B0F0`：固定单元格（标题、说明）
  - `#FFFF00`：可编辑单元格（数据录入）
  - `#CECECE`：不可见单元格（公式、选项）
  - `#0000FF`：明细行
- **命名规则**：纯英文/汉字，或 英文/汉字_数字
- **公式格式**：`${参数名|类型|其他}`，如 `${count|number|required}`

详见 `Lims模板制作.pdf`。

## 项目结构

```
ai-test3/
├── lims_template_generator/
│   ├── __init__.py
│   ├── config.py           # 配置加载
│   ├── wps_reader.py       # win32com 读取 WPS/Excel
│   ├── template_tools.py   # Function Calling 工具定义
│   ├── bailian_client.py   # 阿里云百炼客户端
│   └── lims_generator.py   # 主逻辑
├── main.py
├── config.yaml
├── requirements.txt
├── .env.example
├── 模板原版.xlsx
├── Lims模板制作.pdf
└── README.md
```

## 注意事项

1. 运行前务必先打开 WPS/Excel 并打开目标工作簿
2. 模板文件需为 `.xlsx` 格式
3. 确保工作簿中有需要修改的 Sheet1
