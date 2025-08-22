# SKU混淆检测工具

一个用于判断车厢内SKU混淆检测和分析工具，能够识别尺寸相似的SKU并按混淆难度分级。

## 功能特点

- 🔍 **智能混淆检测**: 基于三维尺寸自动识别相似SKU
- 📊 **多级难度分类**: 按第三边差异将混淆分为4个难度级别
- 📈 **数据可视化**: 提供交互式图表展示分析结果
- 📋 **多种数据源**: 支持预设数据、Excel导入、手动输入
- ⚙️ **灵活配置**: 支持自定义阈值参数
- 📄 **详细报告**: 生成包含统计摘要的Excel报告
- 🔧 **面向对象**: 模块化设计，易于扩展和维护

## 安装要求

```bash
pip install -r requirements.txt
```

## 快速开始

### 基本使用

```python
from sku_confusion_analyzer import SKUConfusionAnalyzer

# 创建分析器
analyzer = SKUConfusionAnalyzer()

# 加载数据（三种方式）
analyzer.load_data('preset')  # 使用预设数据
# analyzer.load_data('excel', 'data.xlsx')  # 从Excel导入
# analyzer.load_data('interactive')  # 交互式输入

# 执行分析
analyzer.analyze_confusion()

# 查看结果
analyzer.print_results()

# 保存到Excel
analyzer.save_to_excel('results.xlsx')

# 显示可视化
fig = analyzer.create_visualization()
fig.show()
```

### 命令行使用

```bash
python sku_confusion_analyzer.py
```

## 配置参数

创建 `config.json` 文件来自定义检测参数：

```json
{
  "dimension_tolerance": 50.0,    // 维度匹配容差(mm)
  "level1_threshold": 150.0,      // 难度1阈值(mm)
  "level2_threshold": 200.0,      // 难度2阈值(mm)
  "level3_threshold": 300.0       // 难度3阈值(mm)
}
```

## 算法说明

### 混淆检测逻辑

1. **维度匹配**: 如果两个SKU的任意两个维度差异≤容差值，则认为可能混淆
2. **第三边差异**: 计算未匹配维度的差异值
3. **难度分级**: 根据第三边差异分为4个级别

### 难度级别

- **难度1**: 第三边差异 ≤ 150mm（极易混淆）
- **难度2**: 150mm < 差异 ≤ 200mm（容易混淆）
- **难度3**: 200mm < 差异 ≤ 300mm（中等混淆）
- **难度4**: 差异 > 300mm（轻微混淆）

## 数据格式

### Excel文件格式

| id | length | width | height | weight |
|----|--------|-------|--------|--------|
| 1  | 260    | 200   | 190    | 1.2    |
| 2  | 355    | 205   | 204    | 3.4    |

### 必需列

- `id`: SKU编号（可选，自动生成）
- `length`: 长度(mm)
- `width`: 宽度(mm) 
- `height`: 高度(mm)
- `weight`: 重量(kg)

## 输出说明

### Excel报告包含

1. **SKU混淆数据**: 主要分析结果
2. **统计摘要**: 整体统计信息
3. **配置参数**: 使用的检测参数

### 可视化图表

- 堆叠柱状图显示每个SKU的混淆分布
- 不同颜色代表不同难度级别
- 支持交互式操作

## API参考

### SKUConfusionAnalyzer

主要分析类，提供完整的混淆检测功能。

#### 方法

- `load_data(source, file_path=None)`: 加载数据
- `analyze_confusion()`: 执行混淆分析
- `generate_summary_stats()`: 生成统计摘要
- `create_visualization()`: 创建可视化图表
- `save_to_excel(output_path)`: 保存结果到Excel
- `print_results()`: 打印分析结果

### ConfusionConfig

配置管理类，用于管理检测参数。

#### 方法

- `from_file(config_path)`: 从文件加载配置
- `save_to_file(config_path)`: 保存配置到文件

### SKU

SKU数据结构类。

#### 属性

- `id`: SKU编号
- `length`, `width`, `height`: 三维尺寸
- `weight`: 重量
- `dimensions`: 尺寸列表
- `volume`: 体积

## 示例

### 自定义配置

```python
from sku_confusion_analyzer import SKUConfusionAnalyzer, ConfusionConfig

# 创建自定义配置
config = ConfusionConfig(
    dimension_tolerance=30.0,  # 更严格的容差
    level1_threshold=100.0     # 更严格的难度1阈值
)

# 使用自定义配置
analyzer = SKUConfusionAnalyzer(config)
```

### 批量处理

```python
import glob

analyzer = SKUConfusionAnalyzer()

# 处理多个Excel文件
for excel_file in glob.glob("data/*.xlsx"):
    analyzer.load_data('excel', excel_file)
    analyzer.analyze_confusion()
    
    output_name = f"results_{Path(excel_file).stem}.xlsx"
    analyzer.save_to_excel(output_name)
```

## 注意事项

1. **数据质量**: 确保输入数据的准确性，所有数值必须大于0
2. **内存使用**: 大量SKU可能消耗较多内存，建议分批处理
3. **性能**: 算法复杂度为O(n²)，SKU数量过多时处理时间较长
4. **单位统一**: 确保所有尺寸使用相同单位（建议mm）

## 更新日志

### v2.0.0
- 重构为面向对象架构
- 添加配置文件支持
- 增加数据可视化功能
- 改进错误处理和日志记录
- 优化Excel输出格式

### v1.0.0
- 基础混淆检测功能
- Excel导入导出
- 命令行界面

## 许可证

MIT License

## 贡献

欢迎提交Issue和Pull Request来改进这个工具！
