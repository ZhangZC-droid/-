#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel 数据处理工具
功能：读取、分析、处理、导出 Excel 数据
依赖：openpyxl, pandas
"""

import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.chart import BarChart, LineChart, PieChart
from pathlib import Path
from typing import Optional, List, Dict, Any
import argparse
import sys


class ExcelProcessor:
    """Excel 数据处理类"""
    
    def __init__(self, file_path: str):
        """初始化处理器"""
        self.file_path = Path(file_path)
        self.df: Optional[pd.DataFrame] = None
        self.wb: Optional[openpyxl.Workbook] = None
        self.ws: Optional[openpyxl.worksheet.worksheet.Worksheet] = None
        
    def read_excel(self, sheet_name: Optional[str] = None) -> pd.DataFrame:
        """读取 Excel 文件"""
        try:
            self.df = pd.read_excel(self.file_path, sheet_name=sheet_name or 0)
            print(f"✅ 成功读取: {self.file_path}")
            print(f"📊 数据维度: {self.df.shape[0]} 行 × {self.df.shape[1]} 列")
            return self.df
        except Exception as e:
            print(f"❌ 读取失败: {e}")
            sys.exit(1)
    
    def quick_analysis(self) -> Dict[str, Any]:
        """快速数据分析"""
        if self.df is None:
            print("⚠️ 请先读取数据")
            return {}
        
        analysis = {
            "行数": len(self.df),
            "列数": len(self.df.columns),
            "列名": list(self.df.columns),
            "数据类型": self.df.dtypes.to_dict(),
            "缺失值统计": self.df.isnull().sum().to_dict(),
            "数值列统计": {}
        }
        
        # 数值列统计
        numeric_cols = self.df.select_dtypes(include=['number']).columns
        for col in numeric_cols:
            analysis["数值列统计"][col] = {
                "最小值": self.df[col].min(),
                "最大值": self.df[col].max(),
                "平均值": round(self.df[col].mean(), 2),
                "中位数": self.df[col].median(),
                "标准差": round(self.df[col].std(), 2)
            }
        
        return analysis
    
    def filter_data(self, column: str, condition: str, value: Any) -> pd.DataFrame:
        """数据筛选"""
        if self.df is None:
            print("⚠️ 请先读取数据")
            return pd.DataFrame()
        
        try:
            # 自动类型转换
            col_dtype = self.df[column].dtype
            if pd.api.types.is_numeric_dtype(col_dtype):
                value = pd.to_numeric(value, errors='coerce')
            elif pd.api.types.is_datetime64_any_dtype(col_dtype):
                value = pd.to_datetime(value, errors='coerce')
            
            if condition == "==":
                filtered = self.df[self.df[column] == value]
            elif condition == ">":
                filtered = self.df[self.df[column] > value]
            elif condition == "<":
                filtered = self.df[self.df[column] < value]
            elif condition == ">=":
                filtered = self.df[self.df[column] >= value]
            elif condition == "<=":
                filtered = self.df[self.df[column] <= value]
            elif condition == "contains":
                filtered = self.df[self.df[column].astype(str).str.contains(str(value), na=False)]
            else:
                print(f"❌ 不支持的条件: {condition}")
                return pd.DataFrame()
            
            print(f"✅ 筛选完成: {len(filtered)} 行 (原 {len(self.df)} 行)")
            return filtered
        except Exception as e:
            print(f"❌ 筛选失败: {e}")
            return pd.DataFrame()
    
    def group_and_aggregate(self, group_by: List[str], agg_dict: Dict[str, List[str]]) -> pd.DataFrame:
        """分组聚合"""
        if self.df is None:
            print("⚠️ 请先读取数据")
            return pd.DataFrame()
        
        try:
            result = self.df.groupby(group_by).agg(agg_dict)
            result.columns = ['_'.join(col).strip() for col in result.columns.values]
            result = result.reset_index()
            print(f"✅ 分组聚合完成: {len(result)} 组")
            return result
        except Exception as e:
            print(f"❌ 分组聚合失败: {e}")
            return pd.DataFrame()
    
    def add_column(self, new_col: str, formula: str) -> None:
        """添加计算列（支持简单表达式）"""
        if self.df is None:
            print("⚠️ 请先读取数据")
            return
        
        try:
            # 安全的表达式计算
            self.df[new_col] = self.df.eval(formula)
            print(f"✅ 新列 '{new_col}' 添加成功")
        except Exception as e:
            print(f"❌ 添加列失败: {e}")
    
    def export_excel(self, output_path: str, data: Optional[pd.DataFrame] = None, 
                     with_style: bool = True) -> None:
        """导出为 Excel（支持样式美化）"""
        df_to_export = data if data is not None else self.df
        
        if df_to_export is None:
            print("⚠️ 没有数据可导出")
            return
        
        try:
            if with_style:
                # 使用 openpyxl 美化
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "数据"
                
                # 写入数据
                for r_idx, row in enumerate(df_to_export.values, 1):
                    for c_idx, value in enumerate(row, 1):
                        ws.cell(row=r_idx + 1, column=c_idx, value=value)
                
                # 写入表头
                for c_idx, col_name in enumerate(df_to_export.columns, 1):
                    cell = ws.cell(row=1, column=c_idx, value=col_name)
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                
                # 自动调整列宽
                for column in ws.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    ws.column_dimensions[column_letter].width = min(max_length + 2, 50)
                
                wb.save(output_path)
            else:
                df_to_export.to_excel(output_path, index=False)
            
            print(f"✅ 导出成功: {output_path}")
        except Exception as e:
            print(f"❌ 导出失败: {e}")
    
    def create_chart(self, chart_type: str, x_col: str, y_cols: List[str], 
                     output_path: str, title: str = "") -> None:
        """创建图表"""
        if self.df is None:
            print("⚠️ 请先读取数据")
            return
        
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            
            # 写入数据
            for c_idx, col in enumerate([x_col] + y_cols, 1):
                ws.cell(row=1, column=c_idx, value=col)
            
            for r_idx, row in enumerate(self.df[[x_col] + y_cols].values, 2):
                for c_idx, value in enumerate(row, 1):
                    ws.cell(row=r_idx, column=c_idx, value=value)
            
            # 创建图表
            if chart_type == "bar":
                chart = BarChart()
            elif chart_type == "line":
                chart = LineChart()
            elif chart_type == "pie":
                chart = PieChart()
            else:
                print(f"❌ 不支持的图表类型: {chart_type}")
                return
            
            chart.title = title
            chart.x_axis.title = x_col
            
            data = openpyxl.chart.Reference(ws, min_col=2, min_row=1, max_col=len(y_cols) + 1, max_row=len(self.df) + 1)
            cats = openpyxl.chart.Reference(ws, min_col=1, min_row=2, max_row=len(self.df) + 1)
            
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            
            ws.add_chart(chart, "E2")
            wb.save(output_path)
            print(f"✅ 图表创建成功: {output_path}")
        except Exception as e:
            print(f"❌ 创建图表失败: {e}")


def print_analysis(analysis: Dict) -> None:
    """打印分析结果"""
    print("\n" + "="*50)
    print("📊 数据分析报告")
    print("="*50)
    print(f"行数: {analysis['行数']}")
    print(f"列数: {analysis['列数']}")
    print(f"\n列名: {', '.join(map(str, analysis['列名']))}")
    
    print("\n缺失值统计:")
    for col, count in analysis['缺失值统计'].items():
        if count > 0:
            print(f"  - {col}: {count}")
    
    if analysis['数值列统计']:
        print("\n数值列统计:")
        for col, stats in analysis['数值列统计'].items():
            print(f"\n  【{col}】")
            for k, v in stats.items():
                print(f"    {k}: {v}")


def main():
    parser = argparse.ArgumentParser(description="Excel 数据处理工具")
    parser.add_argument("file", help="Excel 文件路径")
    parser.add_argument("--sheet", help="工作表名称")
    parser.add_argument("--analyze", action="store_true", help="快速分析")
    parser.add_argument("--filter", nargs=3, metavar=("列名", "条件", "值"), help="筛选数据")
    parser.add_argument("--export", help="导出文件路径")
    parser.add_argument("--chart", nargs=4, metavar=("类型", "X列", "Y列", "输出"), help="创建图表")
    
    args = parser.parse_args()
    
    processor = ExcelProcessor(args.file)
    processor.read_excel(args.sheet)
    
    if args.analyze:
        analysis = processor.quick_analysis()
        print_analysis(analysis)
    
    if args.filter:
        col, cond, val = args.filter
        filtered = processor.filter_data(col, cond, val)
        if not filtered.empty:
            print("\n筛选结果预览:")
            print(filtered.head(10))
    
    if args.export:
        processor.export_excel(args.export)
    
    if args.chart:
        chart_type, x_col, y_col, output = args.chart
        processor.create_chart(chart_type, x_col, [y_col], output, title=f"{y_col} by {x_col}")


if __name__ == "__main__":
    main()
