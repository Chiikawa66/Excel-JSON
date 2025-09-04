from collections import defaultdict
from glob import glob
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import numpy as np
import json
import os
from datetime import datetime
import threading

class ExcelToJSONConverter:
    def __init__(self):
        self.mapping_dict = {}
        
    def load_mapping_file(self, mapping_file_path):
        """
        加载映射文件，返回映射字典
        """
        try:
            mapping_df = pd.read_excel(mapping_file_path)
            mapping_dict = {}
            
            # 处理通用映射
            common_mapping = {}
            common_rows = mapping_df[mapping_df['station_type'].isna()]
            for _, row in common_rows.iterrows():
                csv_field = row['CSV Field Names']
                json_key = row['JSON Key Value']
                if pd.notna(csv_field) and pd.notna(json_key):
                    common_mapping[str(csv_field).strip()] = str(json_key).strip()
            
            mapping_dict['common'] = common_mapping
            
            # 处理特定station_type的映射
            unique_station_types = mapping_df['station_type'].dropna().unique()
            for station_type in unique_station_types:
                station_mapping = common_mapping.copy()
                
                station_rows = mapping_df[mapping_df['station_type'] == station_type]
                for _, row in station_rows.iterrows():
                    csv_field = row['CSV Field Names']
                    json_key = row['JSON Key Value']
                    if pd.notna(csv_field) and pd.notna(json_key):
                        station_mapping[str(csv_field).strip()] = str(json_key).strip()
                
                mapping_dict[station_type] = station_mapping
            
            self.mapping_dict = mapping_dict
            return True
            
        except Exception as e:
            return f"加载映射文件时发生错误: {str(e)}"
    
    def group_data_and_generate_json(self, excel_file_path, output_folder):
        """
        读取Excel文件，按station_type和产品分组，生成JSON文件
        """
        try:
            # 读取前5行来获取元数据
            df_metadata = pd.read_excel(excel_file_path, header=None, nrows=5)
            
            # 提取station_type信息
            station_types_row = df_metadata.iloc[0, 4:].values
            
            # 提取测试项名称
            test_items = df_metadata.iloc[1, 4:].values
            
            # 定义非测试项的列名
            non_test_columns = [
                'uut_start', 'uut_stop', 'test_result', 'station_id', 
                'Test Fixture', 'Test Cavity', 'software_name', 'software_version', 
                'Cavity_id', 'Fixture_id'
            ]
            
            # 创建元数据DataFrame
            metadata_data = []
            for i, (station_type, test_item) in enumerate(zip(station_types_row, test_items)):
                if pd.notna(station_type) and pd.notna(test_item):
                    if test_item in non_test_columns:
                        continue
                    
                    metadata_data.append({
                        'station_type': station_type,
                        'test_item': test_item,
                        'lower_limit': df_metadata.iloc[2, i + 4],
                        'upper_limit': df_metadata.iloc[3, i + 4],
                        'units': df_metadata.iloc[4, i + 4]
                    })
            
            metadata_df = pd.DataFrame(metadata_data)
            
            # 读取实际数据
            df_data = pd.read_excel(excel_file_path, header=1, skiprows=range(2, 5))
            
            # 确保输出文件夹存在
            os.makedirs(output_folder, exist_ok=True)
            
            # 获取公用列
            common_columns = df_data.iloc[:, :4].copy()
            common_columns.columns = ['full_sn', 'site', 'product', 'unit_serial_number']
            
            # 获取所有不同的station_type值
            unique_station_types = np.unique(station_types_row[pd.notna(station_types_row)])
            
            # 对于每种station_type，收集对应的列数据
            for station_type in unique_station_types:
                # 找出该station_type对应的所有列索引
                column_indices = [idx + 4 for idx in np.where(station_types_row == station_type)[0]]
                
                if len(column_indices) > 0:
                    # 提取这些列的数据
                    station_data = df_data.iloc[:, column_indices].copy()
                    
                    # 获取对应的测试项名称作为列名
                    test_item_names = test_items[np.where(station_types_row == station_type)[0]]
                    station_data.columns = [f"{name}" for name in test_item_names]
                    
                    # 添加公用列信息
                    final_data = pd.concat([common_columns.reset_index(drop=True), 
                                          station_data.reset_index(drop=True)], axis=1)
                    
                    # 添加station_type信息作为列
                    final_data['station_type'] = station_type
                    
                    # 为每个station_type创建子文件夹
                    station_folder = os.path.join(output_folder, station_type)
                    os.makedirs(station_folder, exist_ok=True)
                    
                    # 为每个产品生成JSON文件
                    self.generate_json_for_station(final_data, metadata_df, station_type, station_folder)
            
            return True, f"成功生成JSON文件到: {output_folder}"
            
        except Exception as e:
            return False, f"处理文件时发生错误: {str(e)}"
    
    def get_station_suffix(self, station_type):
        """
        根据station_type获取对应的文件后缀
        """
        suffix_mapping = {
            'TEST1': 'TEST_1_CA_TORQUE',
            'TEST2': 'TEST_2_CA_SYNC',
            'TEST4': 'TEST_4_AH_TORQUE',
            'TEST5': 'TEST_5_AH_OPEN_DISPLACEMENT',
            'TEST6': 'TEST_6_AH_CLOSE_DISPLACEMENT',
            'TEST7': 'TEST_7_AH_Z_DISPLACEMENT',
            'TEST8': 'TEST_8_AH_ANGULAR_DISPLACEMENT',
            'TEST9': 'TEST_9_AH_SYNC',
            'TEST10': 'TEST_10_AH_FLATNESS',
            'TEST11': 'TEST_11_AH_DIMENSION'
        }
        return suffix_mapping.get(station_type, station_type)
    
    def generate_json_for_station(self, station_data, metadata_df, station_type, output_folder):
        """
        为指定station_type的每个产品生成JSON文件
        """
        for index, row in station_data.iterrows():
            full_sn = row['full_sn']
            if pd.notna(full_sn) and full_sn != '':
                # 创建JSON数据结构
                json_data = self.create_json_structure(row, metadata_df, station_type)
                
                # 获取对应的后缀
                suffix = self.get_station_suffix(station_type)
                
                # 生成文件名：full_sn + 后缀
                filename = f"{full_sn}_{suffix}.json"
                filepath = os.path.join(output_folder, filename)
                
                # 保存JSON文件
                with open(filepath, 'w', encoding='utf-8') as f:
                    json.dump(json_data, f, indent=2, ensure_ascii=False, default=self.json_serializer)
    
    def json_serializer(self, obj):
        """
        自定义JSON序列化器
        """
        if isinstance(obj, (pd.Timestamp, datetime)):
            return obj.strftime("%Y-%m-%d %H:%M:%S")
        elif pd.isna(obj):
            return ""
        elif isinstance(obj, (np.integer, np.int64)):
            return int(obj)
        elif isinstance(obj, (np.floating, np.float64)):
            return float(obj)
        elif isinstance(obj, np.ndarray):
            return obj.tolist()
        else:
            raise TypeError(f"Object of type {type(obj).__name__} is not JSON serializable")
    
    def format_limit_value(self, value):
        """
        格式化上下限值，保留两位小数
        """
        if pd.isna(value):
            return ""
        
        try:
            formatted_value = round(float(value), 2)
            return formatted_value
        except (ValueError, TypeError):
            return ""
    
    def create_json_structure(self, row, metadata_df, station_type):
        """
        创建JSON数据结构
        """
        # 获取当前station_type的映射
        current_mapping = self.mapping_dict.get(station_type, self.mapping_dict.get('common', {}))
        
        # 构建results数组
        results = []
        
        # 获取该station_type的所有测试项元数据
        station_metadata = metadata_df[metadata_df['station_type'] == station_type]
        
        # 遍历每个测试项
        for _, meta_row in station_metadata.iterrows():
            test_item = meta_row['test_item']
            
            # 检查该测试项在当前行中是否存在
            if test_item in row.index:
                value = row[test_item]
                if isinstance(value, pd.Series):
                    value = value.iloc[0]
                if pd.notna(value):
                    try:
                        test_value = float(value)
                        lower_limit = float(meta_row['lower_limit']) if pd.notna(meta_row['lower_limit']) else float('-inf')
                        upper_limit = float(meta_row['upper_limit']) if pd.notna(meta_row['upper_limit']) else float('inf')
                        test_result = "PASS" if (lower_limit <= test_value <= upper_limit) else "FAIL"
                    except (ValueError, TypeError):
                        test_value = 0.0
                        test_result = "FAIL"
                    
                    lower_limit_val = self.format_limit_value(meta_row['lower_limit'])
                    upper_limit_val = self.format_limit_value(meta_row['upper_limit'])
                    units_val = str(meta_row['units']) if pd.notna(meta_row['units']) else ""
                    
                    mapped_test_item = current_mapping.get(test_item, test_item)
                    
                    result_entry = {
                        "lower_limit": lower_limit_val,
                        "upper_limit": upper_limit_val,
                        "result": test_result,
                        "parametric_keys": mapped_test_item,
                        "test": mapped_test_item,
                        "units": units_val,
                        "value": test_value
                    }
                    results.append(result_entry)
        
        # 从Excel行数据中获取所有需要的值
        def get_mapped_value(original_key, default=""):
            mapped_key = current_mapping.get(original_key, original_key)
            value = row.get(original_key, default) if original_key in row and pd.notna(row.get(original_key)) else default
            return mapped_key, value
        
        test_result_value = row.get('test_result', 'FAIL') if 'test_result' in row and pd.notna(row.get('test_result')) else 'FAIL'
        
        # 构建JSON数据结构
        json_data = {
            "sendResultDetails": {
                get_mapped_value('site')[0]: get_mapped_value('site')[1],
                "station_type": station_type,
                get_mapped_value('product')[0]: get_mapped_value('product')[1]
            },
            "test_attributes": {
                get_mapped_value('unit_serial_number')[0]: get_mapped_value('unit_serial_number')[1],
                get_mapped_value('test_result')[0]: test_result_value,
                get_mapped_value('uut_start')[0]: get_mapped_value('uut_start')[1],
                get_mapped_value('uut_stop')[0]: get_mapped_value('uut_stop')[1]
            },
            "test_station_attributes": {
                get_mapped_value('station_id')[0]: get_mapped_value('station_id')[1],
                get_mapped_value('Test Fixture')[0]: get_mapped_value('Test Fixture')[1],
                get_mapped_value('Test Cavity')[0]: get_mapped_value('Test Cavity')[1],
                get_mapped_value('software_name')[0]: get_mapped_value('software_name')[1],
                get_mapped_value('software_version')[0]: get_mapped_value('software_version')[1]
            },
            "uut_attributes": {
                get_mapped_value('Cavity_id')[0]: get_mapped_value('Cavity_id')[1],
                get_mapped_value('Fixture_id')[0]: get_mapped_value('Fixture_id')[1],
                get_mapped_value('full_sn')[0]: get_mapped_value('full_sn')[1]
            },
            "results": results
        }
        
        return json_data

    def merge_excel_files(self, summary_file, dimension_file, output_file, log_func=None):
        """
        合并summary和dimension两个Excel文件
        """
        try:
            if log_func:
                log_func("正在读取summary文件...")
            summary_df = pd.read_excel(summary_file, header=None)
            
            if log_func:
                log_func("正在读取dimension文件...")
            dimension_df = pd.read_excel(dimension_file, header=None)
            
            # 获取两个文件的列数
            summary_cols = summary_df.shape[1]
            dimension_cols = dimension_df.shape[1] - 4  # 减去要删除的4列
            
            # 创建新的DataFrame来存储结果
            result_data = []
            
            # 处理第1-5行：直接追加到summary后面
            if log_func:
                log_func("正在合并第1-5行数据...")
            for row_idx in range(5):  # 0-4行
                if row_idx < len(summary_df):
                    summary_row = summary_df.iloc[row_idx].tolist()
                else:
                    summary_row = [None] * summary_cols
                    
                if row_idx < len(dimension_df):
                    dimension_row = dimension_df.iloc[row_idx].tolist()
                    # 跳过dimension的前4列
                    dimension_data = dimension_row[4:] if len(dimension_row) > 4 else []
                else:
                    dimension_data = [None] * dimension_cols
                
                # 合并行数据
                new_row = summary_row + dimension_data
                result_data.append(new_row)
            
            # 处理第6行及以后的数据：根据full_sn匹配
            if log_func:
                log_func("正在根据full_sn匹配数据...")
            
            # 创建SN到dimension行数据的映射（从第6行开始）
            sn_to_dimension_data = {}
            for idx in range(5, len(dimension_df)):
                sn = dimension_df.iloc[idx, 0]
                if pd.notna(sn):
                    row_data = dimension_df.iloc[idx].tolist()
                    # 跳过前4列
                    sn_to_dimension_data[sn] = row_data[4:] if len(row_data) > 4 else []
            
            # 处理summary的第6行及以后
            for summary_idx in range(5, len(summary_df)):
                current_sn = summary_df.iloc[summary_idx, 0]
                summary_row = summary_df.iloc[summary_idx].tolist()
                
                if pd.notna(current_sn) and current_sn in sn_to_dimension_data:
                    # 找到匹配的dimension数据
                    dimension_data = sn_to_dimension_data[current_sn]
                else:
                    # 没有匹配，用空值填充
                    dimension_data = [None] * dimension_cols
                
                # 合并数据
                merged_row = summary_row + dimension_data
                result_data.append(merged_row)
            
            # 创建结果DataFrame
            max_cols = max(len(row) for row in result_data) if result_data else 0
            
            # 确保所有行长度一致
            for i in range(len(result_data)):
                if len(result_data[i]) < max_cols:
                    result_data[i].extend([None] * (max_cols - len(result_data[i])))
            
            result_df = pd.DataFrame(result_data)
            
            # 保存结果
            if log_func:
                log_func("正在保存结果文件...")
            result_df.to_excel(output_file, index=False, header=False)
            
            success_msg = f"文件合并完成！结果已保存到: {output_file}\n" \
                         f"原始summary列数: {summary_cols}\n" \
                         f"添加的dimension列数: {dimension_cols}\n" \
                         f"总列数: {max_cols}"
            
            if log_func:
                log_func(success_msg)
                
            return True, success_msg
            
        except Exception as e:
            error_msg = f"处理过程中发生错误: {str(e)}"
            if log_func:
                log_func(error_msg)
            return False, error_msg
class JSONToCSVConverter:
    def __init__(self):
        pass
    
    def json_to_csv(self, json_folder_path, output_csv_path, log_func=None):
        """
        将多个JSON文件转换为CSV格式，同一个full_sn的所有测试项合并到同一行
        按station_type分组，测试项和相应的设备信息列放在一起
        """
        try:
            if log_func:
                log_func("正在查找JSON文件...")
            
            # 查找所有JSON文件
            json_files = []
            for root, dirs, files in os.walk(json_folder_path):
                for file in files:
                    if file.endswith('.json'):
                        json_files.append(os.path.join(root, file))
            
            if not json_files:
                error_msg = f"在文件夹 {json_folder_path} 中未找到JSON文件"
                if log_func:
                    log_func(error_msg)
                return False, error_msg
            
            if log_func:
                log_func(f"找到 {len(json_files)} 个JSON文件")
            
            # 按full_sn和文件分组存储数据
            sn_data = defaultdict(dict)
            metadata_info = defaultdict(dict)
            all_station_types = set()
            station_type_counter = defaultdict(int)
            
            # 处理每个JSON文件
            if log_func:
                log_func("正在处理JSON文件...")
            
            for i, json_file in enumerate(json_files):
                try:
                    if log_func and i % 100 == 0:
                        log_func(f"已处理 {i}/{len(json_files)} 个文件...")
                    
                    with open(json_file, 'r', encoding='utf-8') as f:
                        data = json.load(f)
                    
                    # 提取基本信息
                    send_result = data.get('sendResultDetails', {})
                    test_attrs = data.get('test_attributes', {})
                    station_attrs = data.get('test_station_attributes', {})
                    uut_attrs = data.get('uut_attributes', {})
                    results = data.get('results', [])
                    
                    full_sn = uut_attrs.get('full_sn', 'NA')
                    station_type = send_result.get('station_type', 'NA')
                    
                    if full_sn == 'NA':
                        continue
                    
                    all_station_types.add(station_type)
                    station_type_counter[station_type] += 1
                    
                    # 如果是新的full_sn，初始化基础信息
                    if full_sn not in sn_data:
                        sn_data[full_sn] = {
                            'full_sn': full_sn,
                            'site': send_result.get('site', 'NA'),
                            'product': send_result.get('product', 'NA'),
                            'unit_serial_number': test_attrs.get('unit_serial_number', 'NA'),
                        }
                    
                    # 存储设备信息 - 每个station_type有独立的列
                    equipment_columns = [
                        ('uut_start', test_attrs.get('uut_start', 'NA')),
                        ('uut_stop', test_attrs.get('uut_stop', 'NA')),
                        ('test_result', test_attrs.get('test_result', 'NA')),
                        ('station_id', station_attrs.get('station_id', 'NA')),
                        ('Test Fixture', station_attrs.get('fixture_id', 'NA')),
                        ('Test Cavity', station_attrs.get('head_id', 'NA')),
                        ('software_name', station_attrs.get('software_name', 'NA')),
                        ('software_version', station_attrs.get('software_version', 'NA')),
                        ('Cavity_id', uut_attrs.get('cavity_id', 'NA')),
                        ('Fixture_id', uut_attrs.get('fixture_id', 'NA'))
                    ]
                    
                    # 存储设备信息
                    for col_name, value in equipment_columns:
                        # 为每个station_type创建唯一的列名
                        unique_col_name = f"{col_name}_{station_type}"
                        sn_data[full_sn][unique_col_name] = value
                        
                        # 存储元数据信息
                        metadata_info[unique_col_name] = {
                            'display_name': col_name,  # 显示用的列名
                            'station_type': station_type,
                            'lower_limit': '',
                            'upper_limit': '',
                            'units': '',
                            'column_type': 'equipment'
                        }
                    
                    # 添加测试结果
                    for result in results:
                        test_name = result.get('test', '')
                        if test_name:
                            # 为每个station_type创建唯一的测试项列名
                            unique_test_name = f"{test_name}_{station_type}"
                            
                            sn_data[full_sn][unique_test_name] = result.get('value', 'NA')
                            
                            # 存储元数据信息
                            metadata_info[unique_test_name] = {
                                'display_name': test_name,
                                'station_type': station_type,
                                'lower_limit': result.get('lower_limit', 'NA'),
                                'upper_limit': result.get('upper_limit', 'NA'),
                                'units': result.get('units', 'NA'),
                                'column_type': 'test'
                            }
                    
                except Exception as e:
                    error_msg = f"处理文件 {json_file} 时出错: {str(e)}"
                    if log_func:
                        log_func(error_msg)
                    continue
            
            if not sn_data:
                error_msg = "没有成功处理任何JSON文件"
                if log_func:
                    log_func(error_msg)
                return False, error_msg
            
            if log_func:
                log_func("正在创建DataFrame...")
            
            # 创建DataFrame
            df = pd.DataFrame(list(sn_data.values()))
            
            if df.empty:
                error_msg = "生成的DataFrame为空"
                if log_func:
                    log_func(error_msg)
                return False, error_msg
            
            # 确定基础列
            base_columns = ['full_sn', 'site', 'product', 'unit_serial_number']
            
            # 获取所有列
            all_columns = list(df.columns)
            
            # 按station_type分组排序列
            def get_station_type(col):
                """从列名中提取station_type"""
                if col in base_columns:
                    return ''
                parts = col.rsplit('_', 1)
                if len(parts) == 2:
                    return parts[1]
                return ''
            
            def get_base_name(col):
                """从列名中提取基础名称"""
                if col in base_columns:
                    return col
                parts = col.rsplit('_', 1)
                if len(parts) == 2:
                    return parts[0]
                return col
            
            # 按station_type分组列
            columns_by_station = defaultdict(list)
            for col in all_columns:
                if col in base_columns:
                    continue
                st_type = get_station_type(col)
                columns_by_station[st_type].append(col)
            
            # 对每个station_type的列进行排序：先设备信息列，后测试项列
            equipment_prefixes = [
                'uut_start', 'uut_stop', 'test_result', 'station_id', 
                'Test Fixture', 'Test Cavity', 'software_name', 
                'software_version', 'Cavity_id', 'Fixture_id'
            ]
            
            sorted_columns = base_columns.copy()
            
            # 按station_type字母顺序排序
            for st_type in sorted(columns_by_station.keys()):
                if st_type:  # 跳过空字符串（基础列）
                    station_columns = columns_by_station[st_type]
                    
                    # 分离设备信息列和测试项列
                    equipment_cols = []
                    test_cols = []
                    
                    for col in station_columns:
                        base_name = get_base_name(col)
                        if any(base_name.startswith(prefix) for prefix in equipment_prefixes):
                            equipment_cols.append(col)
                        else:
                            test_cols.append(col)
                    
                    # 对设备信息列按指定顺序排序
                    def equipment_sort_key(col):
                        base_name = get_base_name(col)
                        for i, prefix in enumerate(equipment_prefixes):
                            if base_name.startswith(prefix):
                                return i
                        return len(equipment_prefixes)
                    
                    equipment_cols_sorted = sorted(equipment_cols, key=equipment_sort_key)
                    test_cols_sorted = sorted(test_cols)  # 测试项按字母顺序排序
                    
                    # 添加到最终列顺序
                    sorted_columns.extend(equipment_cols_sorted)
                    sorted_columns.extend(test_cols_sorted)
            
            df = df[sorted_columns]
            
            # 创建显示用的列名（去掉station_type后缀）
            display_columns = []
            for col in sorted_columns:
                if col in base_columns:
                    display_columns.append(col)
                else:
                    # 去掉station_type后缀
                    parts = col.rsplit('_', 1)
                    if len(parts) == 2:
                        display_name = parts[0]
                    else:
                        display_name = col
                    display_columns.append(display_name)
            
            # 创建元数据行
            metadata_rows = self.create_metadata_rows(metadata_info, sorted_columns)
            
            # 创建完整的CSV数据
            csv_data = metadata_rows + [display_columns] + df.values.tolist()
            
            if log_func:
                log_func("正在保存CSV文件...")
            
            # 保存为CSV
            with open(output_csv_path, 'w', encoding='utf-8-sig') as f:
                for row in csv_data:
                    f.write(','.join(map(str, row)) + '\n')
            
            success_msg = f"CSV文件已保存到: {output_csv_path}\n" \
                         f"包含 {len(df)} 个唯一full_sn的记录\n" \
                         f"包含 {len(df.columns)} 列数据\n" \
                         f"所有station_type: {sorted(all_station_types)}"
            
            for st_type, count in station_type_counter.items():
                success_msg += f"\n  {st_type}: {count} 个文件"
            
            if log_func:
                log_func(success_msg)
            
            return True, success_msg
            
        except Exception as e:
            error_msg = f"处理过程中发生错误: {str(e)}"
            if log_func:
                log_func(error_msg)
            return False, error_msg
      
    def excel_json_to_csv(self, excel_file_path, output_csv_path, json_column_prefix="TEST", log_func=None):
        """
        将Excel文件中的JSON字符串转换为CSV格式，同一个full_sn的所有测试项合并到同一行
        按station_type分组，测试项和相应的设备信息列放在一起
        """
        try:
            if log_func:
                log_func(f"读取Excel文件: {excel_file_path}")
            
            # 读取Excel文件
            df_excel = pd.read_excel(excel_file_path)
            
            # 查找包含JSON字符串的列（以指定前缀开头的列）
            json_columns = [col for col in df_excel.columns if col.startswith(json_column_prefix)]
            
            if not json_columns:
                error_msg = f"在Excel文件中未找到以 '{json_column_prefix}' 开头的列"
                if log_func:
                    log_func(error_msg)
                return False, error_msg
            
            if log_func:
                log_func(f"找到 {len(json_columns)} 个包含JSON数据的列: {json_columns}")
            
            # 检查是否有full_sn列
            if 'full_sn' not in df_excel.columns:
                if log_func:
                    log_func("警告: Excel文件中没有找到 'full_sn' 列，将使用行索引作为标识")
                # 添加full_sn列
                df_excel['full_sn'] = [f'ROW_{i+1}' for i in range(len(df_excel))]
            
            # 按full_sn和station_type分组存储数据
            sn_data = defaultdict(dict)
            metadata_info = defaultdict(dict)
            all_station_types = set()
            station_type_counter = defaultdict(int)
            
            # 处理每一行数据
            if log_func:
                log_func("正在处理Excel数据...")
            
            for idx, row in df_excel.iterrows():
                full_sn = row.get('full_sn', f'ROW_{idx+1}')
                
                if pd.isna(full_sn):
                    full_sn = f'ROW_{idx+1}'
                
                # 处理每个包含JSON的列
                for json_col in json_columns:
                    station_type = json_col  # 使用列名作为station_type
                    json_str = row.get(json_col)
                    
                    if pd.isna(json_str) or not isinstance(json_str, str):
                        if log_func and idx < 10:  # 只记录前10个错误避免日志过多
                            log_func(f"第 {idx+1} 行, 列 {json_col} 没有有效的JSON字符串")
                        continue
                    
                    try:
                        # 解析JSON字符串
                        data = json.loads(json_str)
                        
                        all_station_types.add(station_type)
                        station_type_counter[station_type] += 1
                        
                        # 如果是新的full_sn，初始化基础信息
                        if full_sn not in sn_data:
                            sn_data[full_sn] = {
                                'full_sn': full_sn,
                                # 可以从Excel的其他列添加更多基础信息
                            }
                        
                        # 提取JSON中的信息
                        send_result = data.get('sendResultDetails', {})
                        test_attrs = data.get('test_attributes', {})
                        station_attrs = data.get('test_station_attributes', {})
                        uut_attrs = data.get('uut_attributes', {})
                        results = data.get('results', [])
                        
                        # 添加基础信息（如果尚未添加）
                        if 'site' not in sn_data[full_sn]:
                            sn_data[full_sn]['site'] = send_result.get('site', 'NA')
                        if 'product' not in sn_data[full_sn]:
                            sn_data[full_sn]['product'] = send_result.get('product', 'NA')
                        if 'unit_serial_number' not in sn_data[full_sn]:
                            sn_data[full_sn]['unit_serial_number'] = test_attrs.get('unit_serial_number', 'NA')
                        
                        # 存储设备信息 - 每个station_type有独立的列
                        equipment_columns = [
                            ('uut_start', test_attrs.get('uut_start', 'NA')),
                            ('uut_stop', test_attrs.get('uut_stop', 'NA')),
                            ('test_result', test_attrs.get('test_result', 'NA')),
                            ('station_id', station_attrs.get('station_id', 'NA')),
                            ('Test Fixture', station_attrs.get('fixture_id', 'NA')),
                            ('Test Cavity', station_attrs.get('head_id', 'NA')),
                            ('software_name', station_attrs.get('software_name', 'NA')),
                            ('software_version', station_attrs.get('software_version', 'NA')),
                            ('Cavity_id', uut_attrs.get('cavity_id', 'NA')),
                            ('Fixture_id', uut_attrs.get('fixture_id', 'NA'))
                        ]
                        
                        # 存储设备信息
                        for col_name, value in equipment_columns:
                            # 为每个station_type创建唯一的列名
                            unique_col_name = f"{col_name}_{station_type}"
                            sn_data[full_sn][unique_col_name] = value
                            
                            # 存储元数据信息
                            metadata_info[unique_col_name] = {
                                'display_name': col_name,
                                'station_type': station_type,
                                'lower_limit': '',
                                'upper_limit': '',
                                'units': '',
                                'column_type': 'equipment'
                            }
                        
                        # 添加测试结果
                        for result in results:
                            test_name = result.get('test', '')
                            if test_name:
                                # 为每个station_type创建唯一的测试项列名
                                unique_test_name = f"{test_name}_{station_type}"
                                
                                sn_data[full_sn][unique_test_name] = result.get('value', 'NA')
                                
                                # 存储元数据信息
                                metadata_info[unique_test_name] = {
                                    'display_name': test_name,
                                    'station_type': station_type,
                                    'lower_limit': result.get('lower_limit', 'NA'),
                                    'upper_limit': result.get('upper_limit', 'NA'),
                                    'units': result.get('units', 'NA'),
                                    'column_type': 'test'
                                }
                                
                    except json.JSONDecodeError as e:
                        if log_func and idx < 10:  # 只记录前10个错误
                            log_func(f"第 {idx+1} 行, 列 {json_col} 的JSON解析错误: {str(e)}")
                        continue
                    except Exception as e:
                        if log_func and idx < 10:  # 只记录前10个错误
                            log_func(f"处理第 {idx+1} 行, 列 {json_col} 时出错: {str(e)}")
                        continue
            
            if not sn_data:
                error_msg = "没有成功处理任何JSON数据"
                if log_func:
                    log_func(error_msg)
                return False, error_msg
            
            # 创建DataFrame
            if log_func:
                log_func("正在创建DataFrame...")
            df = pd.DataFrame(list(sn_data.values()))
            
            if df.empty:
                error_msg = "生成的DataFrame为空"
                if log_func:
                    log_func(error_msg)
                return False, error_msg
            
            # 确定基础列
            base_columns = ['full_sn', 'site', 'product', 'unit_serial_number']
            
            # 获取所有列
            all_columns = list(df.columns)
            
            # 按station_type分组排序列
            def get_station_type(col):
                """从列名中提取station_type"""
                if col in base_columns:
                    return ''
                parts = col.rsplit('_', 1)
                if len(parts) == 2:
                    return parts[1]
                return ''
            
            def get_base_name(col):
                """从列名中提取基础名称"""
                if col in base_columns:
                    return col
                parts = col.rsplit('_', 1)
                if len(parts) == 2:
                    return parts[0]
                return col
            
            # 按station_type分组列
            columns_by_station = defaultdict(list)
            for col in all_columns:
                if col in base_columns:
                    continue
                st_type = get_station_type(col)
                columns_by_station[st_type].append(col)
            
            # 对每个station_type的列进行排序：先设备信息列，后测试项列
            equipment_prefixes = [
                'uut_start', 'uut_stop', 'test_result', 'station_id', 
                'Test Fixture', 'Test Cavity', 'software_name', 
                'software_version', 'Cavity_id', 'Fixture_id'
            ]
            
            sorted_columns = base_columns.copy()
            
            # 按station_type字母顺序排序
            for st_type in sorted(columns_by_station.keys()):
                if st_type:  # 跳过空字符串（基础列）
                    station_columns = columns_by_station[st_type]
                    
                    # 分离设备信息列和测试项列
                    equipment_cols = []
                    test_cols = []
                    
                    for col in station_columns:
                        base_name = get_base_name(col)
                        if any(base_name.startswith(prefix) for prefix in equipment_prefixes):
                            equipment_cols.append(col)
                        else:
                            test_cols.append(col)
                    
                    # 对设备信息列按指定顺序排序
                    def equipment_sort_key(col):
                        base_name = get_base_name(col)
                        for i, prefix in enumerate(equipment_prefixes):
                            if base_name.startswith(prefix):
                                return i
                        return len(equipment_prefixes)
                    
                    equipment_cols_sorted = sorted(equipment_cols, key=equipment_sort_key)
                    test_cols_sorted = sorted(test_cols)  # 测试项按字母顺序排序
                    
                    # 添加到最终列顺序
                    sorted_columns.extend(equipment_cols_sorted)
                    sorted_columns.extend(test_cols_sorted)
            
            df = df[sorted_columns]
            
            # 创建显示用的列名（去掉station_type后缀）
            display_columns = []
            for col in sorted_columns:
                if col in base_columns:
                    display_columns.append(col)
                else:
                    # 去掉station_type后缀
                    parts = col.rsplit('_', 1)
                    if len(parts) == 2:
                        display_name = parts[0]
                    else:
                        display_name = col
                    display_columns.append(display_name)
            
            # 创建元数据行
            metadata_rows = self.create_metadata_rows(metadata_info, sorted_columns)
            
            # 创建完整的CSV数据
            csv_data = metadata_rows + [display_columns] + df.values.tolist()
            
            if log_func:
                log_func("正在保存CSV文件...")
            
            # 保存为CSV
            with open(output_csv_path, 'w', encoding='utf-8-sig') as f:
                for row in csv_data:
                    f.write(','.join(map(str, row)) + '\n')
            
            success_msg = f"CSV文件已保存到: {output_csv_path}\n" \
                         f"包含 {len(df)} 个唯一full_sn的记录\n" \
                         f"包含 {len(df.columns)} 列数据\n" \
                         f"所有station_type: {sorted(all_station_types)}"
            
            for st_type, count in station_type_counter.items():
                success_msg += f"\n  {st_type}: {count} 个JSON记录"
            
            if log_func:
                log_func(success_msg)
            
            return True, success_msg
            
        except Exception as e:
            error_msg = f"处理过程中发生错误: {str(e)}"
            if log_func:
                log_func(error_msg)
            return False, error_msg
    
    # 保留原有的 json_to_csv 方法和其他方法...
    
    def create_metadata_rows(self, metadata_info, columns):
        """
        创建元数据行（station_type, lower_limit, upper_limit, units）
        """
        # 初始化元数据行
        station_type_row = [''] * len(columns)
        lower_limit_row = [''] * len(columns)
        upper_limit_row = [''] * len(columns)
        units_row = [''] * len(columns)
        
        # 设置前几列的标题
        station_type_row[:4] = ['station_type', '', '', '']
        lower_limit_row[:4] = ['lower_limit', '', '', '']
        upper_limit_row[:4] = ['upper_limit', '', '', '']
        units_row[:4] = ['units', '', '', '']
        
        # 填充元数据
        for i, col in enumerate(columns):
            if col in metadata_info:
                meta = metadata_info[col]
                station_type_row[i] = meta['station_type']
                lower_limit_row[i] = self.format_limit(meta['lower_limit'])
                upper_limit_row[i] = self.format_limit(meta['upper_limit'])
                units_row[i] = meta['units']
        
        return [station_type_row, lower_limit_row, upper_limit_row, units_row]
    
    def format_limit(self, value):
        """格式化限制值，保留3位小数"""
        if isinstance(value, (int, float)) and value != 'NA':
            return round(value, 3)
        return value
class ExcelToJSONApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel-JSON for M2177")
        self.root.geometry("800x600")
        
        # 初始化转换器
        self.converter = ExcelToJSONConverter()
        self.csv_converter = JSONToCSVConverter()
        
        # 创建选项卡
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 使用须知选项卡
        self.instructions_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.instructions_frame, text="使用须知")
        
        # Excel 转 JSON 选项卡
        self.excel_to_json_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.excel_to_json_frame, text="Excel 转 JSON")
        
        # JSON 转 CSV 选项卡（从文件夹）
        self.json_to_csv_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.json_to_csv_frame, text="JSON 转 CSV(文件夹)")
        
        # Excel 转 CSV 选项卡（从Excel）
        self.excel_to_csv_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.excel_to_csv_frame, text="JSON 转 CSV(Excel)")
        
        # 文件合并选项卡
        self.merge_files_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.merge_files_frame, text="文件合并")
        
        # 设置各个界面
        self.setup_excel_to_json_tab()
        self.setup_json_to_csv_tab()
        self.setup_excel_to_csv_tab()
        self.setup_merge_files_tab()
        self.setup_instructions_tab()
        
    def setup_instructions_tab(self):
        """设置使用须知界面"""
        instructions_text = """
        Excel-JSON 转换工具使用须知

        1. Excel 转 JSON 功能：
           - 选择包含测试数据的Excel文件
           - 选择映射文件（定义CSV字段到JSON键的映射）
           - 选择输出目录
           - 点击"开始转换"生成JSON文件
           - 每个station_type(TEST1,TEST2......)里的字段值保证唯一
           - 确保mapper里的对照关系正确

        2. JSON 转 CSV(文件夹) 功能：
           - 选择包含JSON文件的文件夹
           - 选择输出CSV文件路径
           - 点击"开始转换"将多个JSON合并为CSV

        3. JSON 转 CSV(Excel) 功能：
           - 选择包含JSON字符串的Excel文件
           - 设置JSON列前缀（默认为"TEST"）
           - 选择输出CSV文件路径
           - 点击"开始转换"提取JSON数据到CSV

        4. 文件合并功能：
           - 选择Summary文件和Dimension文件
           - 选择输出文件路径
           - 点击"开始合并"将两个文件合并
           - 合并前确保每个full_sn都有对应数据,即summary里的full_sn和dimension里的full_sn一致,在合并后检查有无缺失
           - summary和dimension必须和模版一致,不能增删字段(full_sn,site,product,unit_serial_number),station_type下的测试项可以增删

        注意事项：
        1.数据格式必须符合客户要求
        2.进行数据确认时，只能修改测量值，不能修改字段名

        版本信息：v1.0
        更新日期：2025.9.4 10:05
        有问题请联系：Tyler.Wang@amphenolmcp.com
        """

        # 创建滚动文本框显示使用须知
        instructions_area = scrolledtext.ScrolledText(
            self.instructions_frame, 
            width=80, 
            height=25,
            wrap=tk.WORD,
            font=("Arial", 10)
        )
        instructions_area.pack(fill='both', expand=True, padx=10, pady=10)
        instructions_area.insert('1.0', instructions_text)
        instructions_area.config(state='disabled')  # 设置为只读    

    def setup_excel_to_json_tab(self):
        # Excel 文件选择
        ttk.Label(self.excel_to_json_frame, text="Excel 文件:").grid(row=0, column=0, padx=5, pady=5, sticky='w')
        self.excel_file_path = tk.StringVar()
        ttk.Entry(self.excel_to_json_frame, textvariable=self.excel_file_path, width=50).grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(self.excel_to_json_frame, text="浏览", command=self.browse_excel_file).grid(row=0, column=2, padx=5, pady=5)
        
        # 映射文件选择
        ttk.Label(self.excel_to_json_frame, text="映射文件:").grid(row=1, column=0, padx=5, pady=5, sticky='w')
        self.mapping_file_path = tk.StringVar()
        ttk.Entry(self.excel_to_json_frame, textvariable=self.mapping_file_path, width=50).grid(row=1, column=1, padx=5, pady=5)
        ttk.Button(self.excel_to_json_frame, text="浏览", command=self.browse_mapping_file).grid(row=1, column=2, padx=5, pady=5)
        
        # 输出目录选择
        ttk.Label(self.excel_to_json_frame, text="输出目录:").grid(row=2, column=0, padx=5, pady=5, sticky='w')
        self.output_folder_path = tk.StringVar()
        ttk.Entry(self.excel_to_json_frame, textvariable=self.output_folder_path, width=50).grid(row=2, column=1, padx=5, pady=5)
        ttk.Button(self.excel_to_json_frame, text="浏览", command=self.browse_output_folder).grid(row=2, column=2, padx=5, pady=5)
        
        # 转换按钮
        ttk.Button(self.excel_to_json_frame, text="开始转换", command=self.start_conversion).grid(row=3, column=1, padx=5, pady=10)
        
        # 日志区域
        ttk.Label(self.excel_to_json_frame, text="日志:").grid(row=4, column=0, padx=5, pady=5, sticky='nw')
        self.log_text = scrolledtext.ScrolledText(self.excel_to_json_frame, width=70, height=20)
        self.log_text.grid(row=4, column=1, columnspan=2, padx=5, pady=5, sticky='nsew')
        
        # 配置网格权重
        self.excel_to_json_frame.grid_rowconfigure(4, weight=1)
        self.excel_to_json_frame.grid_columnconfigure(1, weight=1)

    def setup_json_to_csv_tab(self):
        # JSON文件夹选择
        ttk.Label(self.json_to_csv_frame, text="JSON文件夹:").grid(row=0, column=0, padx=5, pady=5, sticky='w')
        self.json_folder_path = tk.StringVar()
        ttk.Entry(self.json_to_csv_frame, textvariable=self.json_folder_path, width=50).grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(self.json_to_csv_frame, text="浏览", command=self.browse_json_folder).grid(row=0, column=2, padx=5, pady=5)
        
        # 输出CSV文件选择
        ttk.Label(self.json_to_csv_frame, text="输出CSV文件:").grid(row=1, column=0, padx=5, pady=5, sticky='w')
        self.output_csv_path = tk.StringVar()
        ttk.Entry(self.json_to_csv_frame, textvariable=self.output_csv_path, width=50).grid(row=1, column=1, padx=5, pady=5)
        ttk.Button(self.json_to_csv_frame, text="浏览", command=self.browse_output_csv).grid(row=1, column=2, padx=5, pady=5)
        
        # 转换按钮
        ttk.Button(self.json_to_csv_frame, text="开始转换", command=self.start_csv_conversion).grid(row=2, column=1, padx=5, pady=10)
        
        # 日志区域
        ttk.Label(self.json_to_csv_frame, text="日志:").grid(row=3, column=0, padx=5, pady=5, sticky='nw')
        self.csv_log_text = scrolledtext.ScrolledText(self.json_to_csv_frame, width=70, height=20)
        self.csv_log_text.grid(row=3, column=1, columnspan=2, padx=5, pady=5, sticky='nsew')
        
        # 配置网格权重
        self.json_to_csv_frame.grid_rowconfigure(3, weight=1)
        self.json_to_csv_frame.grid_columnconfigure(1, weight=1)

    def setup_excel_to_csv_tab(self):
        # Excel 文件选择
        ttk.Label(self.excel_to_csv_frame, text="Excel 文件:").grid(row=0, column=0, padx=5, pady=5, sticky='w')
        self.excel_csv_file_path = tk.StringVar()
        ttk.Entry(self.excel_to_csv_frame, textvariable=self.excel_csv_file_path, width=50).grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(self.excel_to_csv_frame, text="浏览", command=self.browse_excel_csv_file).grid(row=0, column=2, padx=5, pady=5)
        
        # JSON列前缀
        ttk.Label(self.excel_to_csv_frame, text="JSON列前缀:").grid(row=1, column=0, padx=5, pady=5, sticky='w')
        self.json_prefix = tk.StringVar(value="TEST")
        ttk.Entry(self.excel_to_csv_frame, textvariable=self.json_prefix, width=50).grid(row=1, column=1, padx=5, pady=5)
        
        # 输出CSV文件选择
        ttk.Label(self.excel_to_csv_frame, text="输出CSV文件:").grid(row=2, column=0, padx=5, pady=5, sticky='w')
        self.excel_output_csv_path = tk.StringVar()
        ttk.Entry(self.excel_to_csv_frame, textvariable=self.excel_output_csv_path, width=50).grid(row=2, column=1, padx=5, pady=5)
        ttk.Button(self.excel_to_csv_frame, text="浏览", command=self.browse_excel_output_csv).grid(row=2, column=2, padx=5, pady=5)
        
        # 转换按钮
        ttk.Button(self.excel_to_csv_frame, text="开始转换", command=self.start_excel_csv_conversion).grid(row=3, column=1, padx=5, pady=10)
        
        # 日志区域
        ttk.Label(self.excel_to_csv_frame, text="日志:").grid(row=4, column=0, padx=5, pady=5, sticky='nw')
        self.excel_csv_log_text = scrolledtext.ScrolledText(self.excel_to_csv_frame, width=70, height=20)
        self.excel_csv_log_text.grid(row=4, column=1, columnspan=2, padx=5, pady=5, sticky='nsew')
        
        # 配置网格权重
        self.excel_to_csv_frame.grid_rowconfigure(4, weight=1)
        self.excel_to_csv_frame.grid_columnconfigure(1, weight=1)

    def setup_merge_files_tab(self):
        # Summary 文件选择
        ttk.Label(self.merge_files_frame, text="Summary 文件:").grid(row=0, column=0, padx=5, pady=5, sticky='w')
        self.summary_file_path = tk.StringVar()
        ttk.Entry(self.merge_files_frame, textvariable=self.summary_file_path, width=50).grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(self.merge_files_frame, text="浏览", command=self.browse_summary_file).grid(row=0, column=2, padx=5, pady=5)
        
        # Dimension 文件选择
        ttk.Label(self.merge_files_frame, text="Dimension 文件:").grid(row=1, column=0, padx=5, pady=5, sticky='w')
        self.dimension_file_path = tk.StringVar()
        ttk.Entry(self.merge_files_frame, textvariable=self.dimension_file_path, width=50).grid(row=1, column=1, padx=5, pady=5)
        ttk.Button(self.merge_files_frame, text="浏览", command=self.browse_dimension_file).grid(row=1, column=2, padx=5, pady=5)
        
        # 输出文件选择
        ttk.Label(self.merge_files_frame, text="输出文件:").grid(row=2, column=0, padx=5, pady=5, sticky='w')
        self.merge_output_file_path = tk.StringVar()
        ttk.Entry(self.merge_files_frame, textvariable=self.merge_output_file_path, width=50).grid(row=2, column=1, padx=5, pady=5)
        ttk.Button(self.merge_files_frame, text="浏览", command=self.browse_merge_output_file).grid(row=2, column=2, padx=5, pady=5)
        
        # 合并按钮
        ttk.Button(self.merge_files_frame, text="开始合并", command=self.start_merge).grid(row=3, column=1, padx=5, pady=10)
        
        # 日志区域
        ttk.Label(self.merge_files_frame, text="日志:").grid(row=4, column=0, padx=5, pady=5, sticky='nw')
        self.merge_log_text = scrolledtext.ScrolledText(self.merge_files_frame, width=70, height=20)
        self.merge_log_text.grid(row=4, column=1, columnspan=2, padx=5, pady=5, sticky='nsew')
        
        # 配置网格权重
        self.merge_files_frame.grid_rowconfigure(4, weight=1)
        self.merge_files_frame.grid_columnconfigure(1, weight=1)

    def browse_excel_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.excel_file_path.set(file_path)
    
    def browse_mapping_file(self):
        file_path = filedialog.askopenfilename(
            title="选择映射文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.mapping_file_path.set(file_path)
    
    def browse_output_folder(self):
        folder_path = filedialog.askdirectory(title="选择输出目录")
        if folder_path:
            self.output_folder_path.set(folder_path)
    
    def browse_summary_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Summary文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.summary_file_path.set(file_path)
    
    def browse_dimension_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Dimension文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.dimension_file_path.set(file_path)
            
    def browse_json_folder(self):
        folder_path = filedialog.askdirectory(title="选择JSON文件夹")
        if folder_path:
            self.json_folder_path.set(folder_path)
    
    def browse_excel_csv_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.excel_csv_file_path.set(file_path)

    def browse_excel_output_csv(self):
        file_path = filedialog.asksaveasfilename(
            title="选择输出CSV文件",
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if file_path:
            self.excel_output_csv_path.set(file_path)
    
    def browse_output_csv(self):
        file_path = filedialog.asksaveasfilename(
            title="选择输出CSV文件",
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if file_path:
            self.output_csv_path.set(file_path)
            
    def browse_merge_output_file(self):
        file_path = filedialog.asksaveasfilename(
            title="选择输出文件",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if file_path:
            self.merge_output_file_path.set(file_path)
    
    def log_message(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
    
    def merge_log_message(self, message):
        self.merge_log_text.insert(tk.END, message + "\n")
        self.merge_log_text.see(tk.END)
        self.root.update_idletasks()
    
    def csv_log_message(self, message):
        self.csv_log_text.insert(tk.END, message + "\n")
        self.csv_log_text.see(tk.END)
        self.root.update_idletasks()

    def excel_csv_log_message(self, message):
        self.excel_csv_log_text.insert(tk.END, message + "\n")
        self.excel_csv_log_text.see(tk.END)
        self.root.update_idletasks()

    def start_csv_conversion(self):
        json_folder = self.json_folder_path.get()
        output_csv = self.output_csv_path.get()
        
        if not json_folder or not output_csv:
            messagebox.showerror("错误", "请选择JSON文件夹和输出CSV文件路径")
            return
        
        # 在单独的线程中运行转换过程，避免界面冻结
        def conversion_thread():
            def safe_log(msg):
                self.root.after(0, self.csv_log_message, msg)
            safe_log("开始JSON到CSV转换...")
            success, message = self.csv_converter.json_to_csv(json_folder, output_csv, safe_log)
            
            if success:
                safe_log("转换完成！")
                self.root.after(0, lambda: messagebox.showinfo("成功", "JSON到CSV转换完成"))
            else:
                safe_log(f"错误: {message}")
                self.root.after(0, lambda: messagebox.showerror("错误", f"转换失败: {message}"))
        
        thread = threading.Thread(target=conversion_thread)
        thread.daemon = True
        thread.start()
    
    def start_excel_csv_conversion(self):
        excel_file = self.excel_csv_file_path.get()
        output_csv = self.excel_output_csv_path.get()
        json_prefix = self.json_prefix.get()
        
        if not excel_file or not output_csv:
            messagebox.showerror("错误", "请选择Excel文件和输出CSV文件路径")
            return
        
        # 在单独的线程中运行转换过程，避免界面冻结
        def conversion_thread():
            def safe_log(msg):
                self.root.after(0, self.excel_csv_log_message, msg)
            safe_log("开始Excel到CSV转换...")
            success, message = self.csv_converter.excel_json_to_csv(
                excel_file, output_csv, json_prefix, safe_log
            )
            
            if success:
                safe_log("转换完成！")
                self.root.after(0, lambda: messagebox.showinfo("成功", "Excel到CSV转换完成"))
            else:
                safe_log(f"错误: {message}")
                self.root.after(0, lambda: messagebox.showerror("错误", f"转换失败: {message}"))
        
        thread = threading.Thread(target=conversion_thread)
        thread.daemon = True
        thread.start()
    
    def start_conversion(self):
        excel_file = self.excel_file_path.get()
        mapping_file = self.mapping_file_path.get()
        output_folder = self.output_folder_path.get()
        
        if not excel_file or not mapping_file or not output_folder:
            messagebox.showerror("错误", "请选择所有必要的文件和目录")
            return
        
        # 在单独的线程中运行转换过程，避免界面冻结
        def conversion_thread():
            def safe_log(msg):
                self.root.after(0, self.log_message, msg)
            safe_log("开始加载映射文件...")
            result = self.converter.load_mapping_file(mapping_file)
            if result is not True:
                safe_log(f"错误: {result}")
                return
            
            safe_log("映射文件加载成功")
            safe_log("开始处理Excel文件并生成JSON...")
            
            success, message = self.converter.group_data_and_generate_json(excel_file, output_folder)
            if success:
                safe_log(f"转换成功: {message}")
                self.root.after(0, lambda: messagebox.showinfo("成功", "Excel转JSON转换完成"))
            else:
                safe_log(f"错误: {message}")
                self.root.after(0, lambda: messagebox.showerror("错误", f"转换失败: {message}"))
        
        thread = threading.Thread(target=conversion_thread)
        thread.daemon = True
        thread.start()
    
    def start_merge(self):
        summary_file = self.summary_file_path.get()
        dimension_file = self.dimension_file_path.get()
        output_file = self.merge_output_file_path.get()
        
        if not summary_file or not dimension_file or not output_file:
            messagebox.showerror("错误", "请选择所有必要的文件和输出路径")
            return
        
        # 在单独的线程中运行合并过程，避免界面冻结
        def merge_thread():
            def safe_log(msg):
                self.root.after(0, self.merge_log_message, msg)
            safe_log("开始合并文件...")
            success, message = self.converter.merge_excel_files(
                summary_file, dimension_file, output_file, safe_log
            )
            
            if success:
                safe_log("文件合并完成！")
                self.root.after(0, lambda: messagebox.showinfo("成功", "文件合并完成"))
            else:
                safe_log(f"错误: {message}")
                self.root.after(0, lambda: messagebox.showerror("错误", f"合并失败: {message}"))
        
        thread = threading.Thread(target=merge_thread)
        thread.daemon = True
        thread.start()

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelToJSONApp(root)
    root.mainloop()