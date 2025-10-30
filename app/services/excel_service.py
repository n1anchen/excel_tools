import os
import pandas as pd
import zipfile
from typing import List, Dict, Any
from datetime import datetime
import json
import re
from loguru import logger

class ExcelService:
    
    @staticmethod
    def validate_filename(filename: str) -> bool:
        """验证文件名是否包含特殊字符"""
        invalid_chars = r'[<>:"/\\|?*]'
        return not re.search(invalid_chars, filename)
    
    @staticmethod
    def extract_original_filename(temp_file_path: str) -> str:
        """从临时文件路径中提取原始文件名"""
        temp_filename = os.path.basename(temp_file_path)
        
        # 查找 _ORIG_ 标记
        if "_ORIG_" in temp_filename:
            # 提取 _ORIG_ 之后的部分
            orig_part = temp_filename.split("_ORIG_", 1)[1]
            # 还原原始文件名
            original_name = orig_part.replace("_DOT_", ".").replace("_SPACE_", " ")
            return os.path.splitext(original_name)[0]  # 去除扩展名
        else:
            # 如果没有找到标记，使用原来的逻辑
            return os.path.splitext(os.path.basename(temp_file_path))[0]
    
    @staticmethod
    def merge_excel_files(
        file_paths: List[str], 
        title_rows: int, 
        task_id: str,
        result_dir: str
    ) -> str:
        """
        合并多个 Excel 文件
        
        Args:
            file_paths: 文件路径列表
            title_rows: 标题行数
            task_id: 任务ID
            result_dir: 结果目录
            
        Returns:
            输出文件路径
        """
        if title_rows <= 0:
            raise ValueError("标题行数必须大于0")
        
        logger.info(f"开始合并 Excel 文件，任务ID: {task_id}")
        
        # 读取所有文件
        dataframes = []
        file_names = []
        title_df = None
        
        for file_path in file_paths:
            file_name = os.path.basename(file_path)
            # 提取原始文件名
            original_name = ExcelService.extract_original_filename(file_path)
            file_names.append(original_name)
            
            # 读取文件
            if file_path.endswith('.csv'):
                df = pd.read_csv(file_path, encoding='utf-8')
            else:
                df = pd.read_excel(file_path)
            
            logger.info(f"读取文件: {original_name}, 行数: {len(df)}, 列数: {len(df.columns)}")
            
            # 提取标题行（第一个文件）
            if title_df is None:
                title_df = df.head(title_rows).copy()
                logger.info(f"提取标题行: {title_rows} 行")
            
            # 获取数据行（跳过标题）
            data_df = df.iloc[title_rows:].copy() if len(df) > title_rows else pd.DataFrame()
            
            # 添加来源文件列，使用原始文件名
            if not data_df.empty:
                data_df['来源文件'] = original_name
                dataframes.append(data_df)
        
        if not dataframes:
            raise ValueError("没有找到有效的数据行")
        
        # 合并所有数据
        logger.info("开始合并数据...")
        
        # 获取所有列名
        all_columns = set()
        for df in dataframes:
            all_columns.update(df.columns)
        all_columns = list(all_columns)
        
        # 确保来源文件列在最后
        if '来源文件' in all_columns:
            all_columns.remove('来源文件')
            all_columns.append('来源文件')
        
        # 统一列结构
        aligned_dataframes = []
        for df in dataframes:
            aligned_df = pd.DataFrame(columns=all_columns)
            for col in df.columns:
                if col in aligned_df.columns:
                    aligned_df[col] = df[col].values
            aligned_dataframes.append(aligned_df)
        
        # 合并数据
        merged_data = pd.concat(aligned_dataframes, ignore_index=True)
        
        # 为标题添加来源文件列
        if '来源文件' not in title_df.columns:
            title_df['来源文件'] = ''
        
        # 合并标题和数据
        final_df = pd.concat([title_df, merged_data], ignore_index=True)
        
        # 保存结果
        output_dir = os.path.join(result_dir, "merge", task_id)
        os.makedirs(output_dir, exist_ok=True)
        output_file = os.path.join(output_dir, f"{task_id}.xlsx")
        
        final_df.to_excel(output_file, index=False)
        logger.info(f"合并完成，输出文件: {output_file}")
        
        return output_file
    
    @staticmethod
    def split_excel_file(
        file_path: str,
        title_rows: int,
        group_column: str,
        task_id: str,
        result_dir: str
    ) -> str:
        """
        拆分 Excel 文件
        
        Args:
            file_path: 输入文件路径
            title_rows: 标题行数（Excel文件中作为表头的行数，这些行会被保留在每个拆分文件中，但不参与分组）
            group_column: 分组列名
            task_id: 任务ID
            result_dir: 结果目录
            
        Returns:
            压缩文件路径
        """
        logger.info(f"开始拆分 Excel 文件，任务ID: {task_id}")
        
        if title_rows < 0:
            raise ValueError("标题行数不能为负数")
        
        # 根据title_rows参数正确读取文件
        if file_path.endswith('.csv'):
            if title_rows > 0:
                # 如果有标题行，先用header=None读取所有行，然后手动分离
                df_raw = pd.read_csv(file_path, encoding='utf-8', header=None)
            else:
                # 没有标题行，正常读取
                df = pd.read_csv(file_path, encoding='utf-8')
        else:
            if title_rows > 0:
                # 如果有标题行，先用header=None读取所有行，然后手动分离
                df_raw = pd.read_excel(file_path, header=None)
            else:
                # 没有标题行，正常读取
                df = pd.read_excel(file_path)
        
        # 处理有标题行的情况
        if title_rows > 0:
            if len(df_raw) <= title_rows:
                raise ValueError(f"文件总行数({len(df_raw)})不能小于等于标题行数({title_rows})，没有数据行可供分组")
            
            # 提取标题行
            title_rows_data = df_raw.head(title_rows)
            
            # 提取数据行并设置正确的列名
            data_rows = df_raw.iloc[title_rows:].copy()
            if title_rows == 1:
                # 如果只有1行标题，使用第1行作为列名
                data_rows.columns = df_raw.iloc[0].tolist()
            else:
                # 如果有多行标题，使用最后一行作为列名，或者生成默认列名
                try:
                    data_rows.columns = df_raw.iloc[title_rows-1].tolist()
                except:
                    # 如果设置列名失败，使用默认列名
                    data_rows.columns = [f'列{i+1}' for i in range(len(data_rows.columns))]
            
            df = data_rows
            logger.info(f"读取文件: {os.path.basename(file_path)}, 标题行数: {title_rows}, 数据行数: {len(df)}, 列数: {len(df.columns)}")
        else:
            logger.info(f"读取文件: {os.path.basename(file_path)}, 行数: {len(df)}, 列数: {len(df.columns)}")
        
        if len(df) == 0:
            raise ValueError("没有数据行可供分组")
        
        # 检查分组列是否存在
        if group_column not in df.columns:
            raise ValueError(f"未找到分组列: {group_column}")
        
        # 准备数据和标题
        data_df = df.copy()
        data_df.reset_index(drop=True, inplace=True)
        
        # 如果有标题行，我们需要在每个拆分文件中重新创建标题
        if title_rows > 0:
            # 重新构造标题行DataFrame，使用正确的列名但不包含实际数据
            title_df = title_rows_data.copy()
        else:
            # 没有标题行
            title_df = None
        
        # 按分组列分组
        groups = data_df.groupby(group_column, dropna=False)
        
        # 创建输出目录
        output_dir = os.path.join(result_dir, "split", task_id)
        os.makedirs(output_dir, exist_ok=True)
        
        created_files = []
        
        for group_name, group_data in groups:
            # 处理空值和特殊字符
            if pd.isna(group_name) or group_name == '' or group_name is None:
                filename = "未匹配.xlsx"
            else:
                group_name_str = str(group_name).strip()
                # 检查特殊字符
                if not ExcelService.validate_filename(group_name_str):
                    raise ValueError(f"分组值包含特殊字符，无法作为文件名: {group_name_str}")
                filename = f"{group_name_str}.xlsx"
            
            # 确保 group_data 是一个独立的副本并重置索引
            group_data_clean = group_data.copy().reset_index(drop=True)
            
            # 保存文件
            output_file_path = os.path.join(output_dir, filename)
            
            if title_rows > 0:
                # 有标题行的情况：需要手动写入，先写标题行，再写数据
                with pd.ExcelWriter(output_file_path, engine='openpyxl') as writer:
                    # 写入标题行（不包含pandas的列名）
                    title_df.to_excel(writer, index=False, header=False)
                    
                    # 在标题行后面写入数据（从title_rows行开始）
                    group_data_clean.to_excel(writer, index=False, header=False, startrow=title_rows)
            else:
                # 没有标题行，直接保存数据
                group_data_clean.to_excel(output_file_path, index=False)
            
            created_files.append(output_file_path)
            
            logger.info(f"创建文件: {filename}, 数据行数: {len(group_data_clean)}")
        
        # 创建压缩包
        zip_path = os.path.join(output_dir, f"{task_id}.zip")
        with zipfile.ZipFile(zip_path, 'w') as zipf:
            for file_path in created_files:
                arcname = os.path.basename(file_path)
                zipf.write(file_path, arcname)
        
        logger.info(f"拆分完成，创建了 {len(created_files)} 个文件，压缩包: {zip_path}")
        
        return zip_path