# 瞎捣鼓数据

> Excel 数据处理工具集

## 📦 功能特性

- ✅ 读取 Excel 文件（支持 .xlsx, .xls）
- ✅ 快速数据分析（统计、缺失值、分布）
- ✅ 数据筛选（支持多种条件）
- ✅ 分组聚合
- ✅ 添加计算列
- ✅ 导出 Excel（带样式美化）
- ✅ 创建图表（柱状图、折线图、饼图）

## 🚀 快速开始

### 1. 基础使用

```bash
# 读取并分析数据
python excel_processor.py data.xlsx --analyze

# 筛选数据
python excel_processor.py data.xlsx --filter "年龄" ">" 30

# 导出数据
python excel_processor.py data.xlsx --export output.xlsx

# 创建图表
python excel_processor.py data.xlsx --chart bar "月份" "销售额" chart.xlsx
```

### 2. Python 代码中使用

```python
from excel_processor import ExcelProcessor

# 初始化
processor = ExcelProcessor("data.xlsx")

# 读取数据
df = processor.read_excel()

# 快速分析
analysis = processor.quick_analysis()

# 筛选数据
filtered = processor.filter_data("销售额", ">", 10000)

# 分组聚合
result = processor.group_and_aggregate(
    group_by=["地区"],
    agg_dict={"销售额": ["sum", "mean", "count"]}
)

# 添加计算列
processor.add_column("利润率", "利润 / 销售额 * 100")

# 导出
processor.export_excel("result.xlsx", with_style=True)

# 创建图表
processor.create_chart("bar", "月份", ["销售额"], "chart.xlsx", "月度销售")
```

## 📊 支持的操作

| 功能 | 命令行 | Python API |
|------|--------|------------|
| 读取数据 | 自动 | `read_excel()` |
| 数据分析 | `--analyze` | `quick_analysis()` |
| 数据筛选 | `--filter 列 条件 值` | `filter_data()` |
| 导出 Excel | `--export 文件名` | `export_excel()` |
| 创建图表 | `--chart 类型 X列 Y列 输出` | `create_chart()` |

## 🔧 筛选条件支持

- `==` 等于
- `>` 大于
- `<` 小于
- `>=` 大于等于
- `<=` 小于等于
- `contains` 包含（字符串）

## 📈 图表类型

- `bar` - 柱状图
- `line` - 折线图
- `pie` - 饼图

## 🌐 外部 API 集成（可选）

如需更强大的云端处理能力，可集成：

### Aspose.Cells Cloud API

```python
# 示例：使用 Aspose.Cells Cloud
import requests

API_URL = "https://api.aspose.cloud/v3.0/cells"
API_KEY = "your-api-key"

# 上传文件
files = {"file": open("data.xlsx", "rb")}
headers = {"Authorization": f"Bearer {API_KEY}"}
response = requests.post(f"{API_URL}/upload", files=files, headers=headers)

# 转换为 PDF
response = requests.post(
    f"{API_URL}/convert/pdf",
    headers=headers,
    json={"file": "data.xlsx"}
)
```

## 📝 依赖

```
pandas>=3.0.0
openpyxl>=3.1.0
```

安装：
```bash
pip install pandas openpyxl
```

## 📄 License

MIT
