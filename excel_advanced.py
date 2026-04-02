#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel 高级功能模块
包含：数据清洗、合并、对比、自动化报告
"""

import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from pathlib import Path
from typing import Optional, List, Dict, Tuple
import re
from datetime import datetime


class DataCleaner:
    """数据清洗工具"""
    
    def __init__(self, df: pd.DataFrame):
        self.df = df.copy()
        self.clean_log = []
    
    def remove_duplicates(self, subset: Optional[List[str]] = None) -> 'DataCleaner':
        """删除重复行"""
        before = len(self.df)
        self.df = self.df.drop_duplicates(subset=subset)
        after = len(self.df)
        self.clean_log.append(f"删除重复行: {before - after} 行")
        return self
    
    def fill_missing(self, strategy: Dict[str, str]) -> 'DataCleaner':
        """填充缺失值
        
        strategy: {"列名": "策略"}
        策略: "mean", "median", "mode", "ffill", "bfill", "固定值"
        """
        for col, method in strategy.items():
            if col not in self.df.columns:
                continue
            
            missing_count = self.df[col].isnull().sum()
            
            if method == "mean":
                self.df[col].fillna(self.df[col].mean(), inplace=True)
            elif method == "median":
                self.df[col].fillna(self.df[col].median(), inplace=True)
            elif method == "mode":
                self.df[col].fillna(self.df[col].mode()[0], inplace=True)
            elif method == "ffill":
                self.df[col].fillna(method='ffill', inplace=True)
            elif method == "bfill":
                self.df[col].fillna(method='bfill', inplace=True)
            else:
                self.df[col].fillna(method, inplace=True)
            
            self.clean_log.append(f"填充 {col} 缺失值: {missing_count} 个 → {method}")
        
        return self
    
    def remove_outliers(self, columns: List[str], method: str = "iqr", 
                        threshold: float = 1.5) -> 'DataCleaner':
        """移除异常值
        
        method: "iqr" (四分位距) 或 "zscore" (Z分数)
        """
        before = len(self.df)
        
        for col in columns:
            if col not in self.df.columns or not pd.api.types.is_numeric_dtype(self.df[col]):
                continue
            
            if method == "iqr":
                Q1 = self.df[col].quantile(0.25)
                Q3 = self.df[col].quantile(0.75)
                IQR = Q3 - Q1
                lower = Q1 - threshold * IQR
                upper = Q3 + threshold * IQR
                self.df = self.df[(self.df[col] >= lower) & (self.df[col] <= upper)]
            elif method == "zscore":
                mean = self.df[col].mean()
                std = self.df[col].std()
                self.df = self.df[abs((self.df[col] - mean) / std) <= threshold]
        
        after = len(self.df)
        self.clean_log.append(f"移除异常值: {before - after} 行 ({method} 方法)")
        return self
    
    def standardize_text(self, column: str, operations: List[str]) -> 'DataCleaner':
        """文本标准化
        
        operations: "strip", "lower", "upper", "title", "remove_spaces"
        """
        if column not in self.df.columns:
            return self
        
        for op in operations:
            if op == "strip":
                self.df[column] = self.df[column].astype(str).str.strip()
            elif op == "lower":
                self.df[column] = self.df[column].astype(str).str.lower()
            elif op == "upper":
                self.df[column] = self.df[column].astype(str).str.upper()
            elif op == "title":
                self.df[column] = self.df[column].astype(str).str.title()
            elif op == "remove_spaces":
                self.df[column] = self.df[column].astype(str).str.replace(r'\s+', ' ', regex=True)
        
        self.clean_log.append(f"文本标准化: {column} → {', '.join(operations)}")
        return self
    
    def rename_columns(self, mapping: Dict[str, str]) -> 'DataCleaner':
        """重命名列"""
        self.df.rename(columns=mapping, inplace=True)
        self.clean_log.append(f"重命名列: {len(mapping)} 个")
        return self
    
    def get_result(self) -> Tuple[pd.DataFrame, List[str]]:
        """获取清洗结果和日志"""
        return self.df, self.clean_log


class ExcelMerger:
    """Excel 文件合并工具"""
    
    def __init__(self):
        self.dataframes: List[pd.DataFrame] = []
        self.file_names: List[str] = []
    
    def add_file(self, file_path: str, sheet: Optional[str] = None) -> 'ExcelMerger':
        """添加文件"""
        df = pd.read_excel(file_path, sheet_name=sheet or 0)
        self.dataframes.append(df)
        self.file_names.append(Path(file_path).name)
        return self
    
    def merge_vertical(self) -> pd.DataFrame:
        """垂直合并（追加行）"""
        result = pd.concat(self.dataframes, ignore_index=True)
        print(f"✅ 垂直合并: {len(self.file_names)} 个文件 → {len(result)} 行")
        return result
    
    def merge_horizontal(self) -> pd.DataFrame:
        """水平合并（追加列）"""
        result = pd.concat(self.dataframes, axis=1)
        print(f"✅ 水平合并: {len(self.file_names)} 个文件 → {result.shape[1]} 列")
        return result
    
    def merge_by_key(self, key_column: str, how: str = "outer") -> pd.DataFrame:
        """按键合并（类似 SQL JOIN）
        
        how: "inner", "outer", "left", "right"
        """
        result = self.dataframes[0]
        for df in self.dataframes[1:]:
            result = result.merge(df, on=key_column, how=how)
        print(f"✅ 按键合并: {len(self.file_names)} 个文件 → {len(result)} 行")
        return result


class ExcelComparator:
    """Excel 文件对比工具"""
    
    def __init__(self, file1: str, file2: str):
        self.df1 = pd.read_excel(file1)
        self.df2 = pd.read_excel(file2)
        self.file1 = Path(file1).name
        self.file2 = Path(file2).name
    
    def compare_structure(self) -> Dict:
        """对比结构（列、行数）"""
        return {
            "文件1": {
                "名称": self.file1,
                "行数": len(self.df1),
                "列数": len(self.df1.columns),
                "列名": list(self.df1.columns)
            },
            "文件2": {
                "名称": self.file2,
                "行数": len(self.df2),
                "列数": len(self.df2.columns),
                "列名": list(self.df2.columns)
            },
            "差异": {
                "行数差异": len(self.df2) - len(self.df1),
                "列数差异": len(self.df2.columns) - len(self.df1.columns),
                "新增列": list(set(self.df2.columns) - set(self.df1.columns)),
                "删除列": list(set(self.df1.columns) - set(self.df2.columns))
            }
        }
    
    def compare_data(self, key_column: str) -> pd.DataFrame:
        """对比数据差异（基于主键）"""
        merged = self.df1.merge(
            self.df2, 
            on=key_column, 
            how="outer", 
            suffixes=("_文件1", "_文件2"),
            indicator=True
        )
        
        diff = merged[merged["_merge"] != "both"]
        
        result = pd.DataFrame({
            key_column: diff[key_column],
            "状态": diff["_merge"].map({
                "left_only": "仅文件1",
                "right_only": "仅文件2"
            })
        })
        
        return result
    
    def find_changes(self, key_column: str, compare_columns: List[str]) -> pd.DataFrame:
        """找出具体变化"""
        merged = self.df1.merge(
            self.df2,
            on=key_column,
            how="inner",
            suffixes=("_旧", "_新")
        )
        
        changes = []
        for col in compare_columns:
            col_old = f"{col}_旧"
            col_new = f"{col}_新"
            
            if col_old in merged.columns and col_new in merged.columns:
                diff = merged[merged[col_old] != merged[col_new]]
                for _, row in diff.iterrows():
                    changes.append({
                        "主键": row[key_column],
                        "字段": col,
                        "旧值": row[col_old],
                        "新值": row[col_new]
                    })
        
        return pd.DataFrame(changes)


class ReportGenerator:
    """自动化报告生成器"""
    
    def __init__(self, df: pd.DataFrame, title: str = "数据分析报告"):
        self.df = df
        self.title = title
        self.sections = []
    
    def add_summary_section(self, name: str) -> 'ReportGenerator':
        """添加汇总统计"""
        numeric_cols = self.df.select_dtypes(include='number').columns
        
        summary = self.df[numeric_cols].describe().T
        summary["缺失值"] = self.df[numeric_cols].isnull().sum()
        summary["缺失率%"] = (summary["缺失值"] / len(self.df) * 100).round(2)
        
        self.sections.append({
            "type": "summary",
            "name": name,
            "data": summary
        })
        return self
    
    def add_group_section(self, name: str, group_by: str, 
                          agg_col: str, agg_func: str) -> 'ReportGenerator':
        """添加分组统计"""
        if agg_func == "sum":
            result = self.df.groupby(group_by)[agg_col].sum()
        elif agg_func == "mean":
            result = self.df.groupby(group_by)[agg_col].mean()
        elif agg_func == "count":
            result = self.df.groupby(group_by)[agg_col].count()
        elif agg_func == "max":
            result = self.df.groupby(group_by)[agg_col].max()
        elif agg_func == "min":
            result = self.df.groupby(group_by)[agg_col].min()
        else:
            result = self.df.groupby(group_by)[agg_col].agg(agg_func)
        
        result = result.sort_values(ascending=False)
        
        self.sections.append({
            "type": "group",
            "name": name,
            "data": result.to_frame(agg_func)
        })
        return self
    
    def add_top_n_section(self, name: str, column: str, 
                          n: int = 10, ascending: bool = False) -> 'ReportGenerator':
        """添加 Top N 排行"""
        top_n = self.df.nlargest(n, column) if not ascending else self.df.nsmallest(n, column)
        
        self.sections.append({
            "type": "top_n",
            "name": name,
            "data": top_n
        })
        return self
    
    def export(self, output_path: str) -> None:
        """导出报告"""
        wb = openpyxl.Workbook()
        
        # 标题样式
        title_font = Font(bold=True, size=16, color="2F5496")
        section_font = Font(bold=True, size=12, color="FFFFFF")
        section_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
        header_fill = PatternFill(start_color="D6DCE4", end_color="D6DCE4", fill_type="solid")
        
        # 标题页
        ws = wb.active
        ws.title = "报告概览"
        ws["A1"] = self.title
        ws["A1"].font = title_font
        ws["A2"] = f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        ws["A3"] = f"数据量: {len(self.df)} 行"
        ws["A4"] = f"字段数: {len(self.df.columns)} 列"
        
        # 各章节
        for idx, section in enumerate(self.sections, 1):
            ws = wb.create_sheet(title=f"第{idx}节-{section['name'][:20]}")
            
            # 章节标题
            ws["A1"] = section["name"]
            ws["A1"].font = section_font
            ws["A1"].fill = section_fill
            ws.merge_cells("A1:E1")
            
            # 数据
            data = section["data"]
            if isinstance(data, pd.DataFrame):
                # 表头
                for c_idx, col in enumerate(data.columns, 1):
                    cell = ws.cell(row=3, column=c_idx, value=col)
                    cell.fill = header_fill
                    cell.font = Font(bold=True)
                
                # 数据行
                for r_idx, row in enumerate(data.values, 4):
                    for c_idx, value in enumerate(row, 1):
                        ws.cell(row=r_idx, column=c_idx, value=value)
                
                # 索引列
                for r_idx, idx_val in enumerate(data.index, 4):
                    ws.cell(row=r_idx, column=0, value=idx_val)
        
        wb.save(output_path)
        print(f"✅ 报告已生成: {output_path}")


# 使用示例
if __name__ == "__main__":
    # 示例：数据清洗
    print("="*50)
    print("数据清洗示例")
    print("="*50)
    
    df = pd.DataFrame({
        "姓名": ["  张三  ", "李四", "王五", "张三", None],
        "年龄": [25, None, 35, 25, 40],
        "薪资": [5000, 8000, 12000, 5000, 100000]  # 100000 是异常值
    })
    
    print("\n原始数据:")
    print(df)
    
    cleaner = DataCleaner(df)
    clean_df, log = (cleaner
        .remove_duplicates()
        .fill_missing({"年龄": "mean"})
        .remove_outliers(["薪资"], method="iqr")
        .standardize_text("姓名", ["strip", "title"])
        .get_result())
    
    print("\n清洗日志:")
    for item in log:
        print(f"  - {item}")
    
    print("\n清洗后数据:")
    print(clean_df)
