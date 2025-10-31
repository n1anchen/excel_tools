import os
import pandas as pd
import zipfile
from typing import List, Dict, Any
from datetime import datetime
import json
import re
from loguru import logger
from openpyxl import load_workbook, Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
from openpyxl.worksheet.merge import MergedCellRange
import copy

class ExcelService:
    
    @staticmethod
    def extract_headers(file_path: str, title_rows: int) -> List[str]:
        """
        从 Excel 文件中提取标题行的列名
        根据文件格式选择处理方案：
        - xlsx文件：尝试使用openpyxl读取所有标题行信息，失败时回落到pandas
        - 其他格式：使用pandas，只取最后一行标题作为列名
        
        Args:
            file_path: 文件路径
            title_rows: 标题行数
            
        Returns:
            列名列表
        """
        logger.info(f"提取标题行，文件: {file_path}, 标题行数: {title_rows}")
        
        if title_rows <= 0:
            raise ValueError("标题行数必须大于0")
        
        file_ext = os.path.splitext(file_path)[1].lower()
        
        # 仅当文件格式为xlsx时尝试使用openpyxl方案
        if file_ext == '.xlsx':
            logger.info("尝试使用openpyxl方案提取标题行")
            try:
                from openpyxl import load_workbook
                wb = load_workbook(file_path, data_only=True)
                ws = wb.active
                
                # 检查文件行数
                if ws.max_row < title_rows:
                    raise ValueError(f"文件总行数({ws.max_row})小于标题行数({title_rows})")
                
                # openpyxl方案：提取最后一行标题作为列名（与pandas保持一致的接口）
                # 但内部能够访问所有标题行的完整信息
                header_row_idx = title_rows  # openpyxl是1-based索引
                headers = []
                
                for col_idx in range(1, ws.max_column + 1):
                    cell_value = ws.cell(row=header_row_idx, column=col_idx).value
                    if cell_value is not None and str(cell_value).strip():
                        headers.append(str(cell_value).strip())
                    else:
                        # 如果列名为空，使用列索引作为默认名称
                        headers.append(f"列{col_idx}")
                
                logger.info(f"openpyxl方案提取到 {len(headers)} 个列名: {headers}")
                return headers
                
            except Exception as e:
                logger.warning(f"openpyxl方案失败，回落到pandas方案: {str(e)}")
        else:
            logger.info(f"文件格式为{file_ext}，使用pandas方案提取标题行")
        
        # pandas方案（默认方案或回落方案）
        try:
            # 读取文件
            if file_path.endswith('.csv'):
                df_raw = pd.read_csv(file_path, encoding='utf-8', header=None)
            else:
                df_raw = pd.read_excel(file_path, header=None)
            
            if len(df_raw) < title_rows:
                raise ValueError(f"文件总行数({len(df_raw)})小于标题行数({title_rows})")
            
            # pandas方案：只提取最后一行标题作为列名
            header_row = df_raw.iloc[title_rows - 1]
            
            # 转换为字符串列表，过滤空值
            headers = []
            for i, val in enumerate(header_row):
                if pd.notna(val) and str(val).strip():
                    headers.append(str(val).strip())
                else:
                    # 如果列名为空，使用列索引作为默认名称
                    headers.append(f"列{i+1}")
            
            logger.info(f"pandas方案提取到 {len(headers)} 个列名: {headers}")
            return headers
            
        except Exception as e:
            logger.error(f"提取标题行失败: {str(e)}")
            raise ValueError(f"提取标题行失败: {str(e)}")
    
    @staticmethod
    def copy_cell_format(source_cell, target_cell):
        """复制单元格格式"""
        if source_cell.has_style:
            # 复制字体
            if source_cell.font:
                target_cell.font = Font(
                    name=source_cell.font.name,
                    size=source_cell.font.size,
                    bold=source_cell.font.bold,
                    italic=source_cell.font.italic,
                    vertAlign=source_cell.font.vertAlign,
                    underline=source_cell.font.underline,
                    strike=source_cell.font.strike,
                    color=source_cell.font.color
                )
            
            # 复制边框
            if source_cell.border:
                target_cell.border = Border(
                    left=source_cell.border.left,
                    right=source_cell.border.right,
                    top=source_cell.border.top,
                    bottom=source_cell.border.bottom,
                    diagonal=source_cell.border.diagonal,
                    diagonal_direction=source_cell.border.diagonal_direction,
                    outline=source_cell.border.outline,
                    diagonalUp=source_cell.border.diagonalUp,
                    diagonalDown=source_cell.border.diagonalDown
                )
            
            # 复制填充
            if source_cell.fill:
                target_cell.fill = PatternFill(
                    fill_type=source_cell.fill.fill_type,
                    start_color=source_cell.fill.start_color,
                    end_color=source_cell.fill.end_color
                )
            
            # 复制对齐
            if source_cell.alignment:
                target_cell.alignment = Alignment(
                    horizontal=source_cell.alignment.horizontal,
                    vertical=source_cell.alignment.vertical,
                    text_rotation=source_cell.alignment.text_rotation,
                    wrap_text=source_cell.alignment.wrap_text,
                    shrink_to_fit=source_cell.alignment.shrink_to_fit,
                    indent=source_cell.alignment.indent
                )
            
            # 复制数字格式
            target_cell.number_format = source_cell.number_format
    
    @staticmethod
    def copy_title_rows_with_openpyxl(source_wb_path: str, target_ws, title_rows: int):
        """
        使用openpyxl复制标题行及其格式到目标工作表（仅适用于xlsx文件）
        
        Args:
            source_wb_path: 源文件路径
            target_ws: 目标工作表
            title_rows: 标题行数
        """
        try:
            source_wb = load_workbook(source_wb_path, data_only=False)
            source_ws = source_wb.active
            
            # 复制标题行的数据和格式
            for row_idx in range(1, title_rows + 1):
                for col_idx in range(1, source_ws.max_column + 1):
                    source_cell = source_ws.cell(row=row_idx, column=col_idx)
                    target_cell = target_ws.cell(row=row_idx, column=col_idx)
                    
                    # 复制值
                    target_cell.value = source_cell.value
                    
                    # 复制格式
                    ExcelService.copy_cell_format(source_cell, target_cell)
            
            # 复制合并单元格
            for merged_range in source_ws.merged_cells.ranges:
                # 只复制在标题行范围内的合并单元格
                if merged_range.min_row <= title_rows:
                    # 如果合并单元格跨越了标题行边界，需要调整范围
                    if merged_range.max_row > title_rows:
                        # 创建一个新的合并范围，只包含标题行部分
                        new_range = MergedCellRange(
                            min_col=merged_range.min_col,
                            min_row=merged_range.min_row,
                            max_col=merged_range.max_col,
                            max_row=title_rows
                        )
                        target_ws.merge_cells(str(new_range))
                    else:
                        # 完全在标题行范围内，直接复制
                        target_ws.merge_cells(str(merged_range))
            
            # 复制行高
            for row_idx in range(1, title_rows + 1):
                if source_ws.row_dimensions[row_idx].height:
                    target_ws.row_dimensions[row_idx].height = source_ws.row_dimensions[row_idx].height
            
            # 复制列宽
            for col_letter in source_ws.column_dimensions:
                if source_ws.column_dimensions[col_letter].width:
                    target_ws.column_dimensions[col_letter].width = source_ws.column_dimensions[col_letter].width
                    
        except Exception as e:
            logger.warning(f"openpyxl复制格式时发生错误: {str(e)}")
            raise e

    @staticmethod
    def copy_title_rows_with_pandas(source_file_path: str, target_ws, title_rows: int):
        """
        使用pandas复制标题行到目标工作表（适用于所有格式文件，但只复制数据，不复制格式）
        
        Args:
            source_file_path: 源文件路径
            target_ws: 目标工作表
            title_rows: 标题行数（对pandas来说，实际只会复制最后一行作为标题）
        """
        try:
            # 读取文件获取标题
            if source_file_path.endswith('.csv'):
                df_raw = pd.read_csv(source_file_path, encoding='utf-8', header=None)
            else:
                df_raw = pd.read_excel(source_file_path, header=None)
            
            if len(df_raw) < title_rows:
                raise ValueError(f"文件总行数({len(df_raw)})小于标题行数({title_rows})")
            
            # pandas方案：只复制最后一行标题（第title_rows-1行）
            header_row = df_raw.iloc[title_rows - 1] if title_rows > 0 else df_raw.iloc[0]
            
            # 将标题行写入目标工作表的第一行
            for col_idx, value in enumerate(header_row, start=1):
                target_ws.cell(row=1, column=col_idx, value=value)
                
            logger.info(f"pandas方案：复制了1行标题（原第{title_rows}行）")
                    
        except Exception as e:
            logger.warning(f"pandas复制标题时发生错误: {str(e)}")
            raise e

    @staticmethod
    def copy_title_rows_with_format(source_wb_path: str, target_ws, title_rows: int):
        """
        智能选择复制标题行的方案
        
        Args:
            source_wb_path: 源文件路径
            target_ws: 目标工作表
            title_rows: 标题行数
        """
        file_ext = os.path.splitext(source_wb_path)[1].lower()
        
        # 仅当文件格式为xlsx时使用openpyxl方案
        if file_ext == '.xlsx':
            logger.info(f"使用openpyxl方案复制标题行，文件: {source_wb_path}")
            try:
                ExcelService.copy_title_rows_with_openpyxl(source_wb_path, target_ws, title_rows)
                return
            except Exception as e:
                logger.warning(f"openpyxl方案失败，回落到pandas方案: {str(e)}")
        else:
            logger.info(f"文件格式为{file_ext}，使用pandas方案复制标题行")
        
        # 其他情况或openpyxl失败时，使用pandas方案
        ExcelService.copy_title_rows_with_pandas(source_wb_path, target_ws, title_rows)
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
            # 获取真实的文件扩展名
            file_ext = os.path.splitext(temp_filename)[1]  # 如 .xlsx
            # 去掉扩展名后还原原始文件名
            name_without_ext = os.path.splitext(orig_part)[0]
            restored_name = name_without_ext.replace("_DOT_", ".").replace("_SPACE_", " ")
            # 重新组合完整的原始文件名
            original_name = restored_name + file_ext
            return original_name
        else:
            # 如果没有找到标记，使用原来的逻辑
            return os.path.splitext(os.path.basename(temp_file_path))[0]
    
    @staticmethod
    def merge_excel_files(
        file_infos: List[dict], 
        title_rows: int, 
        task_id: str,
        result_dir: str
    ) -> str:
        """
        合并多个 Excel 文件
        
        Args:
            file_infos: 文件信息列表，每个元素包含 {temp_path: str, original_name: str} 或只是文件路径字符串（兼容旧版本）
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
        first_file_path = None
        first_file_ext = None
        first_file_columns = None  # 记录第一个文件的列名，作为统一标准
        
        for file_info in file_infos:
            # 兼容新旧格式
            if isinstance(file_info, dict):
                # 新格式：包含文件信息
                file_path = file_info['temp_path']
                original_name = file_info['original_name']
            else:
                # 旧格式：只有文件路径，需要解析
                file_path = file_info
                original_name = ExcelService.extract_original_filename(file_path)
            
            # 记录第一个文件的路径和扩展名，用于决定标题复制方案
            if first_file_path is None:
                first_file_path = file_path
                first_file_ext = os.path.splitext(file_path)[1].lower()
            
            file_names.append(original_name)
            
            # 根据文件格式选择读取方式
            if file_path.endswith('.csv'):
                if title_rows > 0:
                    # 有标题行，先读取所有行
                    df_raw = pd.read_csv(file_path, encoding='utf-8', header=None)
                    if len(df_raw) <= title_rows:
                        logger.warning(f"文件 {original_name} 行数不足，跳过")
                        continue
                    # 设置正确的列名并获取数据
                    df = df_raw.iloc[title_rows:].copy()
                    df.columns = df_raw.iloc[title_rows-1].tolist() if title_rows > 0 else range(len(df.columns))
                else:
                    df = pd.read_csv(file_path, encoding='utf-8')
            else:
                if title_rows > 0:
                    # 有标题行，先读取所有行
                    df_raw = pd.read_excel(file_path, header=None)
                    if len(df_raw) <= title_rows:
                        logger.warning(f"文件 {original_name} 行数不足，跳过")
                        continue
                    # 设置正确的列名并获取数据
                    df = df_raw.iloc[title_rows:].copy()
                    df.columns = df_raw.iloc[title_rows-1].tolist() if title_rows > 0 else range(len(df.columns))
                else:
                    df = pd.read_excel(file_path)
            
            # 如果是第一个文件，记录其列名作为标准
            if first_file_columns is None:
                first_file_columns = df.columns.tolist()
                logger.info(f"以第一个文件的列名为准: {first_file_columns}")
            
            logger.info(f"读取文件: {original_name}, 数据行数: {len(df)}, 列数: {len(df.columns)}")
            
            # 添加来源文件列，使用原始文件名
            if not df.empty:
                df['来源文件'] = original_name
                dataframes.append(df)
        
        if not dataframes:
            raise ValueError("没有找到有效的数据行")
        
        # 合并所有数据
        logger.info("开始合并数据...")
        
        # 使用第一个文件的列名作为最终输出的标准列名
        # 添加来源文件列
        final_columns = first_file_columns + ['来源文件']
        logger.info(f"最终输出列名（以第一个文件为准）: {final_columns}")
        
        # 统一列结构：所有文件都按第一个文件的列名对齐
        aligned_dataframes = []
        for df in dataframes:
            aligned_df = pd.DataFrame(columns=final_columns)
            
            # 按照第一个文件的列名顺序填充数据
            for col in first_file_columns:
                if col in df.columns:
                    aligned_df[col] = df[col].values
                else:
                    # 如果某个文件缺少第一个文件中的列，用空值填充
                    aligned_df[col] = None
                    logger.warning(f"文件缺少列'{col}'，已用空值填充")
            
            # 填充来源文件列
            aligned_df['来源文件'] = df['来源文件'].values
            
            aligned_dataframes.append(aligned_df)
        
        # 合并数据
        merged_data = pd.concat(aligned_dataframes, ignore_index=True)
        
        # 保存结果
        output_dir = os.path.join(result_dir, "merge", task_id)
        os.makedirs(output_dir, exist_ok=True)
        output_file = os.path.join(output_dir, f"{task_id}.xlsx")
        
        # 根据第一个文件的格式决定保存方式
        if first_file_ext == '.xlsx' and title_rows > 0:
            logger.info("使用openpyxl方案保存合并文件（保留格式）")
            try:
                # 使用openpyxl保存，保留标题格式
                wb = Workbook()
                ws = wb.active
                
                # 复制第一个文件的标题行格式（前面的列）
                ExcelService.copy_title_rows_with_openpyxl(first_file_path, ws, title_rows)
                
                # 手动添加"来源文件"列的标题（在最后一列）
                if title_rows > 0:
                    # 在最后一行标题（第title_rows行）添加"来源文件"
                    last_col = len(first_file_columns) + 1  # +1因为是1-based索引
                    ws.cell(row=title_rows, column=last_col, value="来源文件")
                
                # 添加数据行
                data_start_row = title_rows + 1
                for r_idx, row in enumerate(dataframe_to_rows(merged_data, index=False, header=False), start=data_start_row):
                    for c_idx, value in enumerate(row, start=1):
                        ws.cell(row=r_idx, column=c_idx, value=value)
                
                wb.save(output_file)
                logger.info(f"openpyxl方案合并完成，输出文件: {output_file}")
            except Exception as e:
                logger.warning(f"openpyxl方案失败，回落到pandas方案: {str(e)}")
                # 回落到pandas方案
                if title_rows > 0:
                    # 创建标题行（使用第一个文件的列名）
                    title_row_data = pd.DataFrame([final_columns], columns=final_columns)
                    final_df = pd.concat([title_row_data, merged_data], ignore_index=True)
                else:
                    final_df = merged_data
                final_df.to_excel(output_file, index=False, header=(title_rows == 0))
                logger.info(f"pandas方案合并完成，输出文件: {output_file}")
        else:
            logger.info("使用pandas方案保存合并文件")
            # pandas方案：标题行作为第一行数据
            if title_rows > 0:
                # 创建标题行（使用第一个文件的列名）
                title_row_data = pd.DataFrame([final_columns], columns=final_columns)
                final_df = pd.concat([title_row_data, merged_data], ignore_index=True)
                final_df.to_excel(output_file, index=False, header=False)
            else:
                merged_data.to_excel(output_file, index=False)
            logger.info(f"pandas方案合并完成，输出文件: {output_file}")
        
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
                # 有标题行的情况：根据文件格式选择处理方案
                file_ext = os.path.splitext(file_path)[1].lower()
                
                if file_ext == '.xlsx':
                    logger.info(f"使用openpyxl方案保存拆分文件: {filename}")
                    try:
                        # 使用openpyxl保留格式
                        wb = Workbook()
                        ws = wb.active
                        
                        # 复制标题行及其格式（直接复制所有标题行）
                        ExcelService.copy_title_rows_with_openpyxl(file_path, ws, title_rows)
                        
                        # 然后添加数据行
                        data_start_row = title_rows + 1
                        for r_idx, row in enumerate(dataframe_to_rows(group_data_clean, index=False, header=False), start=data_start_row):
                            for c_idx, value in enumerate(row, start=1):
                                ws.cell(row=r_idx, column=c_idx, value=value)
                        
                        wb.save(output_file_path)
                    except Exception as e:
                        logger.warning(f"openpyxl方案失败，回落到pandas方案: {str(e)}")
                        # 回落到pandas方案
                        header_row = pd.DataFrame([group_data_clean.columns.tolist()], columns=group_data_clean.columns)
                        final_df = pd.concat([header_row, group_data_clean], ignore_index=True)
                        final_df.to_excel(output_file_path, index=False, header=False)
                else:
                    logger.info(f"文件格式为{file_ext}，使用pandas方案保存拆分文件: {filename}")
                    # pandas方案：只包含标题行所在的那1行
                    header_row = pd.DataFrame([group_data_clean.columns.tolist()], columns=group_data_clean.columns)
                    final_df = pd.concat([header_row, group_data_clean], ignore_index=True)
                    final_df.to_excel(output_file_path, index=False, header=False)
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