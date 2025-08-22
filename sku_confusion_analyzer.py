"""
SKU混淆检测工具
用于检测物流仓储中尺寸相似的SKU，按照混淆难度分级
"""

import pandas as pd
import numpy as np
from itertools import combinations, permutations
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Union
import json
import logging
from dataclasses import dataclass, asdict
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill, Font
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots


@dataclass
class ConfusionConfig:
    """混淆检测配置"""
    dimension_tolerance: float = 50.0  # 维度匹配容差 (mm)
    level1_threshold: float = 150.0    # 难度1阈值 (mm)
    level2_threshold: float = 200.0    # 难度2阈值 (mm)
    level3_threshold: float = 300.0    # 难度3阈值 (mm)
    
    @classmethod
    def from_file(cls, config_path: Union[str, Path]) -> 'ConfusionConfig':
        """从JSON文件加载配置"""
        with open(config_path, 'r', encoding='utf-8') as f:
            config_data = json.load(f)
        return cls(**config_data)
    
    def save_to_file(self, config_path: Union[str, Path]):
        """保存配置到JSON文件"""
        with open(config_path, 'w', encoding='utf-8') as f:
            json.dump(asdict(self), f, indent=2, ensure_ascii=False)


@dataclass
class SKU:
    """SKU数据结构"""
    id: int
    length: float
    width: float
    height: float
    weight: float
    
    @property
    def dimensions(self) -> List[float]:
        """获取三维尺寸列表"""
        return [self.length, self.width, self.height]
    
    @property
    def volume(self) -> float:
        """计算体积"""
        return self.length * self.width * self.height
    
    def __str__(self) -> str:
        return f"SKU{self.id}({self.length}×{self.width}×{self.height}mm, {self.weight}kg)"


class SKUConfusionAnalyzer:
    """SKU混淆分析器"""
    
    def __init__(self, config: Optional[ConfusionConfig] = None):
        self.config = config or ConfusionConfig()
        self.logger = self._setup_logger()
        self.skus: List[SKU] = []
        self.confusion_results: Dict = {}
        
    def _setup_logger(self) -> logging.Logger:
        """设置日志记录器"""
        logger = logging.getLogger('SKUConfusionAnalyzer')
        logger.setLevel(logging.INFO)
        
        if not logger.handlers:
            handler = logging.StreamHandler()
            formatter = logging.Formatter(
                '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
            )
            handler.setFormatter(formatter)
            logger.addHandler(handler)
            
        return logger
    
    def load_data_from_preset(self) -> pd.DataFrame:
        """加载预设数据"""
        data = {
            'id': [1, 2, 3, 4, 5, 6],
            'length': [260, 355, 492, 390, 563, 280],
            'width': [200, 205, 220, 370, 270, 180],
            'height': [190, 204, 210, 195, 373, 120],
            'weight': [1.2, 3.4, 3.6, 10, 9, 2.26]
        }
        return pd.DataFrame(data)
    
    def load_data_from_excel(self, file_path: Union[str, Path]) -> pd.DataFrame:
        """从Excel文件加载数据，智能识别单位并转换"""
        file_path = Path(file_path)
        if not file_path.exists():
            raise FileNotFoundError(f"Excel文件不存在: {file_path}")
        
        try:
            df = pd.read_excel(file_path)
            required_cols = ['length', 'width', 'height', 'weight']
            
            if not all(col in df.columns for col in required_cols):
                missing_cols = [col for col in required_cols if col not in df.columns]
                raise ValueError(f"Excel文件缺少必要列: {missing_cols}")
            
            if 'id' not in df.columns:
                df['id'] = range(1, len(df) + 1)
            
            # 智能单位转换
            df = self._convert_units(df)
            
            return df
            
        except Exception as e:
            self.logger.error(f"读取Excel文件失败: {e}")
            raise
    
    def _convert_units(self, df: pd.DataFrame) -> pd.DataFrame:
        """智能识别并转换单位"""
        df_converted = df.copy()
        
        # 处理尺寸单位 (length, width, height)
        dimension_cols = ['length', 'width', 'height']
        for col in dimension_cols:
            if col in df_converted.columns:
                df_converted[col] = df_converted[col].apply(self._convert_dimension_unit)
                
        # 处理重量单位 (weight)
        if 'weight' in df_converted.columns:
            df_converted['weight'] = df_converted['weight'].apply(self._convert_weight_unit)
        
        return df_converted
    
    def _convert_dimension_unit(self, value: float) -> float:
        """转换尺寸单位：如果是一位小数格式（xx.x），认为是cm转为mm；否则按mm处理"""
        try:
            # 检查原始数值是否为一位小数格式
            # 将数值乘以10看是否为整数，如果是则认为是一位小数格式的cm单位
            multiplied = value * 10
            
            # 检查是否接近整数（容差0.0001）
            if abs(multiplied - round(multiplied)) < 0.0001:
                # 进一步检查：确保原数值确实有小数部分或者是整数.0的形式
                value_str = f"{value:.1f}"  # 格式化为一位小数
                if '.' in value_str:
                    # cm转为mm，乘以10
                    converted_value = value * 10
                    self.logger.info(f"检测到cm单位: {value}cm -> {converted_value}mm")
                    return converted_value
            
            # 按mm处理
            return value
        except:
            # 如果转换失败，返回原值
            return value
    
    def _convert_weight_unit(self, value: float) -> float:
        """转换重量单位：根据数值范围智能判断g或kg单位"""
        try:
            # 智能判断单位策略：
            # 如果重量值 >= 50，可能是克(g)单位，转换为kg
            # 如果重量值 < 50，可能是千克(kg)单位，保持不变
            if value >= 50:
                # 假设是g单位，转换为kg
                converted_value = value / 1000
                self.logger.info(f"检测到g单位: {value}g -> {converted_value}kg")
                return converted_value
            else:
                # 假设是kg单位，保持不变
                return value
        except:
            # 如果转换失败，返回原值
            return value
    
    def load_data_interactive(self) -> pd.DataFrame:
        """交互式数据输入"""
        skus_data = {'id': [], 'length': [], 'width': [], 'height': [], 'weight': []}
        
        print('\n--- 输入SKU数据 ---')
        while True:
            try:
                sku_id = len(skus_data['id']) + 1
                print(f"\n输入SKU {sku_id} 的信息:")
                length = float(input('长度(mm): '))
                width = float(input('宽度(mm): '))
                height = float(input('高度(mm): '))
                weight = float(input('重量(kg): '))
                
                if any(v <= 0 for v in [length, width, height, weight]):
                    print('错误：所有数值必须大于0')
                    continue
                
                skus_data['id'].append(sku_id)
                skus_data['length'].append(length)
                skus_data['width'].append(width)
                skus_data['height'].append(height)
                skus_data['weight'].append(weight)
                
                if input('继续输入？(y/n): ').lower() != 'y':
                    break
                    
            except ValueError:
                print('输入错误，请输入有效数字')
            except KeyboardInterrupt:
                print('\n输入已取消')
                exit()
        
        return pd.DataFrame(skus_data)
    
    def load_data(self, source: str = 'interactive', file_path: Optional[str] = None) -> None:
        """加载数据的统一接口"""
        if source == 'preset':
            df = self.load_data_from_preset()
        elif source == 'excel':
            if not file_path:
                raise ValueError("Excel模式需要提供文件路径")
            df = self.load_data_from_excel(file_path)
        else:  # interactive
            df = self.load_data_interactive()
        
        # 数据验证
        self._validate_data(df)
        
        # 转换为SKU对象列表
        self.skus = [
            SKU(
                id=int(row['id']),
                length=float(row['length']),
                width=float(row['width']),
                height=float(row['height']),
                weight=float(row['weight'])
            )
            for _, row in df.iterrows()
        ]
        
        self.logger.info(f"成功加载 {len(self.skus)} 个SKU数据")
    
    def _validate_data(self, df: pd.DataFrame) -> None:
        """验证数据有效性"""
        required_cols = ['id', 'length', 'width', 'height', 'weight']
        if not all(col in df.columns for col in required_cols):
            raise ValueError(f"数据缺少必要列: {required_cols}")
        
        # 检查数值有效性
        numeric_cols = ['length', 'width', 'height', 'weight']
        for col in numeric_cols:
            if (df[col] <= 0).any():
                raise ValueError(f"列 {col} 包含无效值（必须大于0）")
        
        # 检查ID唯一性
        if df['id'].duplicated().any():
            raise ValueError("ID列包含重复值")
    
    def _check_dimension_match(self, sku1: SKU, sku2: SKU) -> Tuple[bool, Optional[float]]:
        """检查两个SKU是否在维度上匹配"""
        dims1, dims2 = sku1.dimensions, sku2.dimensions
        tolerance = self.config.dimension_tolerance
        
        # 方法1：检查固定顺序的两个维度组合
        for dim_indices in combinations(range(3), 2):
            dim1_idx, dim2_idx = dim_indices
            if (abs(dims1[dim1_idx] - dims2[dim1_idx]) <= tolerance and 
                abs(dims1[dim2_idx] - dims2[dim2_idx]) <= tolerance):
                
                third_dim_idx = [i for i in range(3) if i not in dim_indices][0]
                third_dim_diff = abs(dims1[third_dim_idx] - dims2[third_dim_idx])
                return True, third_dim_diff
        
        # 方法2：检查所有可能的维度排列
        for perm in permutations(dims2):
            matched_dims = sum(1 for i in range(3) if abs(dims1[i] - perm[i]) <= tolerance)
            if matched_dims >= 2:
                third_dim_diff = max(abs(dims1[i] - perm[i]) for i in range(3))
                return True, third_dim_diff
        
        return False, None
    
    def _classify_confusion_level(self, third_dim_diff: float) -> str:
        """根据第三边差异分类混淆级别"""
        if third_dim_diff <= self.config.level1_threshold:
            return 'level1'
        elif third_dim_diff <= self.config.level2_threshold:
            return 'level2'
        elif third_dim_diff <= self.config.level3_threshold:
            return 'level3'
        else:
            return 'level4'
    
    def analyze_confusion(self) -> Dict:
        """分析SKU混淆关系"""
        if not self.skus:
            raise ValueError("请先加载数据")
        
        # 初始化结果字典
        confusion_dict = {
            sku.id: {
                'level1': [], 'level2': [], 'level3': [], 'level4': [], 'all': []
            } for sku in self.skus
        }
        
        # 分析所有SKU对
        total_pairs = len(list(combinations(self.skus, 2)))
        processed_pairs = 0
        
        for sku1, sku2 in combinations(self.skus, 2):
            is_matched, third_dim_diff = self._check_dimension_match(sku1, sku2)
            
            if is_matched:
                level = self._classify_confusion_level(third_dim_diff)
                
                # 双向添加混淆关系
                confusion_dict[sku1.id][level].append(sku2.id)
                confusion_dict[sku1.id]['all'].append(sku2.id)
                confusion_dict[sku2.id][level].append(sku1.id)
                confusion_dict[sku2.id]['all'].append(sku1.id)
            
            processed_pairs += 1
            if processed_pairs % 100 == 0:
                self.logger.info(f"已处理 {processed_pairs}/{total_pairs} 个SKU对")
        
        # 排序结果
        for sku_id in confusion_dict:
            for level in confusion_dict[sku_id]:
                confusion_dict[sku_id][level] = sorted(confusion_dict[sku_id][level])
        
        self.confusion_results = confusion_dict
        self.logger.info("混淆分析完成")
        return confusion_dict
    
    def generate_summary_stats(self) -> Dict:
        """生成统计摘要"""
        if not self.confusion_results:
            raise ValueError("请先运行混淆分析")
        
        stats = {
            'total_skus': len(self.skus),
            'confused_skus': 0,
            'level_counts': {'level1': 0, 'level2': 0, 'level3': 0, 'level4': 0},
            'avg_confusions_per_sku': 0,
            'max_confusions': 0,
            'min_confusions': float('inf')
        }
        
        total_confusions = 0
        for sku_id, confusions in self.confusion_results.items():
            if confusions['all']:
                stats['confused_skus'] += 1
                total_confusions += len(confusions['all'])
                stats['max_confusions'] = max(stats['max_confusions'], len(confusions['all']))
                stats['min_confusions'] = min(stats['min_confusions'], len(confusions['all']))
                
                for level in ['level1', 'level2', 'level3', 'level4']:
                    stats['level_counts'][level] += len(confusions[level])
        
        stats['avg_confusions_per_sku'] = total_confusions / len(self.skus) if self.skus else 0
        if stats['min_confusions'] == float('inf'):
            stats['min_confusions'] = 0
            
        return stats
    
    def create_visualization(self) -> go.Figure:
        """创建可视化图表"""
        if not self.confusion_results:
            raise ValueError("请先运行混淆分析")
        
        # 准备数据
        sku_ids = []
        level1_counts = []
        level2_counts = []
        level3_counts = []
        level4_counts = []
        
        for sku in self.skus:
            sku_ids.append(f"SKU{sku.id}")
            confusions = self.confusion_results[sku.id]
            level1_counts.append(len(confusions['level1']))
            level2_counts.append(len(confusions['level2']))
            level3_counts.append(len(confusions['level3']))
            level4_counts.append(len(confusions['level4']))
        
        # 创建堆叠柱状图
        fig = go.Figure()
        
        fig.add_trace(go.Bar(
            name='难度1 (≤150mm)',
            x=sku_ids,
            y=level1_counts,
            marker_color='lightgreen'
        ))
        
        fig.add_trace(go.Bar(
            name='难度2 (150-200mm)',
            x=sku_ids,
            y=level2_counts,
            marker_color='yellow'
        ))
        
        fig.add_trace(go.Bar(
            name='难度3 (200-300mm)',
            x=sku_ids,
            y=level3_counts,
            marker_color='orange'
        ))
        
        fig.add_trace(go.Bar(
            name='难度4 (>300mm)',
            x=sku_ids,
            y=level4_counts,
            marker_color='red'
        ))
        
        fig.update_layout(
            title='SKU混淆分析结果',
            xaxis_title='SKU编号',
            yaxis_title='混淆SKU数量',
            barmode='stack',
            template='plotly_white'
        )
        
        return fig
    
    def save_to_excel(self, output_path: Union[str, Path], include_charts: bool = True) -> None:
        """保存结果到Excel文件"""
        if not self.confusion_results:
            raise ValueError("请先运行混淆分析")
        
        output_path = Path(output_path)
        
        # 准备数据
        result_data = []
        for sku in self.skus:
            confusions = self.confusion_results[sku.id]
            result_data.append({
                'id': sku.id,
                'length': sku.length,
                'width': sku.width,
                'height': sku.height,
                'weight': sku.weight,
                'volume': sku.volume,
                'confused_level1': ', '.join(map(str, confusions['level1'])),
                'confused_level2': ', '.join(map(str, confusions['level2'])),
                'confused_level3': ', '.join(map(str, confusions['level3'])),
                'confused_level4': ', '.join(map(str, confusions['level4'])),
                'confused_all': ', '.join(map(str, confusions['all'])),
                'total_confusions': len(confusions['all'])
            })
        
        df = pd.DataFrame(result_data)
        
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # 主数据表
            df.to_excel(writer, sheet_name='SKU混淆数据', index=False)
            
            # 统计摘要表
            stats = self.generate_summary_stats()
            stats_df = pd.DataFrame([
                ['总SKU数量', stats['total_skus']],
                ['有混淆的SKU数量', stats['confused_skus']],
                ['平均每个SKU的混淆数', f"{stats['avg_confusions_per_sku']:.2f}"],
                ['最大混淆数', stats['max_confusions']],
                ['最小混淆数', stats['min_confusions']],
                ['难度1混淆总数', stats['level_counts']['level1']],
                ['难度2混淆总数', stats['level_counts']['level2']],
                ['难度3混淆总数', stats['level_counts']['level3']],
                ['难度4混淆总数', stats['level_counts']['level4']]
            ], columns=['指标', '数值'])
            stats_df.to_excel(writer, sheet_name='统计摘要', index=False)
            
            # 配置信息表
            config_df = pd.DataFrame([
                ['维度匹配容差', f'{self.config.dimension_tolerance}mm', 
                 '两个SKU在两个维度上的最大允许差异值，用于判断是否为混淆SKU'],
                ['混淆难度1阈值', f'{self.config.level1_threshold}mm', 
                 f'第三维度差异 ≤ {self.config.level1_threshold}mm'],
                ['混淆难度2阈值', f'{self.config.level2_threshold}mm', 
                 f'第三维度差异在 {self.config.level1_threshold}mm - {self.config.level2_threshold}mm之间'],
                ['混淆难度3阈值', f'{self.config.level3_threshold}mm', 
                 f'第三维度差异在 {self.config.level2_threshold}mm - {self.config.level3_threshold}mm之间'],
                ['混淆难度4', f'> {self.config.level3_threshold}mm', 
                 f'第三维度差异 > {self.config.level3_threshold}mm'],
                ['', '', ''],
                ['混淆检测原理', '', '当两个SKU的三个尺寸中有两个维度差异在容差范围内时，判定为混淆SKU'],
                ['混淆难度分级', '', '根据第三个维度的差异大小，将混淆程度分为4个等级'],
                ['单位说明', '', '所有尺寸单位统一为毫米(mm)，重量单位为千克(kg)'],
                ['数据来源', '', 'Excel文件支持智能单位识别：cm自动转换为mm，g自动转换为kg']
            ], columns=['参数名称', '参数值', '详细说明'])
            config_df.to_excel(writer, sheet_name='配置参数', index=False)
            
            # 格式化工作表
            self._format_excel_sheets(writer)
        
        self.logger.info(f"结果已保存到: {output_path}")
    
    def _format_excel_sheets(self, writer):
        """格式化Excel工作表"""
        workbook = writer.book
        
        # 格式化主数据表
        if 'SKU混淆数据' in writer.sheets:
            worksheet = writer.sheets['SKU混淆数据']
            
            # 设置列宽
            for column in worksheet.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                
                adjusted_width = min((max_length + 2) * 1.2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
                
                # 设置样式
                for cell in column:
                    cell.alignment = Alignment(wrap_text=True, vertical='center')
            
            # 设置标题行样式
            for cell in worksheet[1]:
                cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
                cell.font = Font(bold=True)
            
            # 应用条件格式化到数据行
            self._apply_conditional_formatting(worksheet)
        
        # 格式化统计摘要工作表
        if '统计摘要' in writer.sheets:
            worksheet = writer.sheets['统计摘要']
            for col in ['A', 'B']:
                worksheet.column_dimensions[col].width = 25
            
            for cell in worksheet[1]:
                cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
                cell.font = Font(bold=True)
        
        # 格式化配置参数工作表
        if '配置参数' in writer.sheets:
            worksheet = writer.sheets['配置参数']
            # 设置列宽
            worksheet.column_dimensions['A'].width = 20  # 参数名称
            worksheet.column_dimensions['B'].width = 15  # 参数值
            worksheet.column_dimensions['C'].width = 60  # 详细说明
            
            # 设置标题行样式
            for cell in worksheet[1]:
                cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
                cell.font = Font(bold=True)
            
            # 设置所有单元格自动换行和垂直居中
            for row in worksheet.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical='center')
    
    def _apply_conditional_formatting(self, worksheet):
        """对SKU混淆数据工作表应用条件格式化"""
        # 定义字体样式
        red_bold_font = Font(color="FF0000", bold=True)    # 红色加粗
        blue_bold_font = Font(color="0000FF", bold=True)   # 蓝色加粗
        
        # 获取列索引（从第2行开始，第1行是标题）
        column_mapping = {
            'length': 2,   # B列
            'width': 3,    # C列
            'height': 4,   # D列
            'weight': 5    # E列
        }
        
        # 遍历每一行数据（从第2行开始）
        for row_idx in range(2, worksheet.max_row + 1):
            # 获取当前行的尺寸和重量值
            length_cell = worksheet.cell(row=row_idx, column=column_mapping['length'])
            width_cell = worksheet.cell(row=row_idx, column=column_mapping['width'])
            height_cell = worksheet.cell(row=row_idx, column=column_mapping['height'])
            weight_cell = worksheet.cell(row=row_idx, column=column_mapping['weight'])
            
            try:
                length_val = float(length_cell.value)
                width_val = float(width_cell.value)
                height_val = float(height_cell.value)
                weight_val = float(weight_cell.value)
                
                # 检查尺寸条件并设置格式
                dimensions = [length_val, width_val, height_val]
                dimension_cells = [length_cell, width_cell, height_cell]
                
                for dim_val, dim_cell in zip(dimensions, dimension_cells):
                    if dim_val <= 200:
                        # 任意一维尺寸≤200mm：红色加粗
                        dim_cell.font = red_bold_font
                    elif dim_val >= 800:
                        # 任意一维尺寸≥800mm：蓝色加粗
                        dim_cell.font = blue_bold_font
                
                # 检查重量条件并设置格式
                if weight_val <= 2:
                    # 重量≤2kg：红色加粗
                    weight_cell.font = red_bold_font
                    
            except (ValueError, TypeError):
                # 如果数值转换失败，跳过该行
                continue
    
    def print_results(self) -> None:
        """打印分析结果"""
        if not self.confusion_results:
            raise ValueError("请先运行混淆分析")
        
        print("\n" + "="*60)
        print("SKU混淆分析结果")
        print("="*60)
        
        # 打印统计摘要
        stats = self.generate_summary_stats()
        print(f"\n📊 统计摘要:")
        print(f"  总SKU数量: {stats['total_skus']}")
        print(f"  有混淆的SKU: {stats['confused_skus']}")
        print(f"  平均混淆数: {stats['avg_confusions_per_sku']:.2f}")
        print(f"  最大混淆数: {stats['max_confusions']}")
        
        print(f"\n🎯 难度分布:")
        for level, count in stats['level_counts'].items():
            level_name = {'level1': '难度1', 'level2': '难度2', 'level3': '难度3', 'level4': '难度4'}[level]
            print(f"  {level_name}: {count}")
        
        # 打印详细结果
        print(f"\n📋 详细混淆关系:")
        for sku in self.skus:
            confusions = self.confusion_results[sku.id]
            if confusions['all']:
                print(f"\n{sku}:")
                for level in ['level1', 'level2', 'level3', 'level4']:
                    if confusions[level]:
                        level_names = {
                            'level1': '难度1(≤150mm)',
                            'level2': '难度2(150-200mm)',
                            'level3': '难度3(200-300mm)',
                            'level4': '难度4(>300mm)'
                        }
                        print(f"  {level_names[level]}: {confusions[level]}")


def main():
    """主函数"""
    print("🏭 SKU混淆检测工具")
    print("="*50)
    
    # 创建分析器
    analyzer = SKUConfusionAnalyzer()
    
    try:
        # 选择数据源
        print("\n请选择数据输入方式:")
        print("1. 使用预设数据 (y)")
        print("2. 从Excel文件导入 (e)")
        print("3. 手动输入 (m)")
        
        choice = input("\n请选择 (y/e/m): ").lower()
        
        if choice == 'y':
            analyzer.load_data('preset')
        elif choice == 'e':
            excel_path = input("请输入Excel文件路径: ")
            analyzer.load_data('excel', excel_path)
        else:
            analyzer.load_data('interactive')
        
        # 显示加载的数据
        print(f"\n✅ 成功加载 {len(analyzer.skus)} 个SKU:")
        for sku in analyzer.skus:
            print(f"  {sku}")
        
        # 执行分析
        print("\n🔍 开始混淆分析...")
        analyzer.analyze_confusion()
        
        # 显示结果
        analyzer.print_results()
        
        # 保存结果
        save_choice = input("\n💾 是否保存结果到Excel？(y/n): ").lower()
        if save_choice == 'y':
            output_path = input("请输入输出文件路径 (默认: sku_confusion_results.xlsx): ").strip()
            if not output_path:
                output_path = "sku_confusion_results.xlsx"
            
            analyzer.save_to_excel(output_path)
        
        # 显示可视化
        viz_choice = input("\n📊 是否显示可视化图表？(y/n): ").lower()
        if viz_choice == 'y':
            fig = analyzer.create_visualization()
            fig.show()
        
    except Exception as e:
        print(f"❌ 错误: {e}")
        logging.error(f"程序执行错误: {e}")


if __name__ == "__main__":
    main()
