#!/usr/bin/env python3
"""
文档比对脚本

直接比较标准文档和新需求文档，无需网页界面
结果输出到outputs目录
支持Excel文件格式
"""

import os
import json
import requests
from datetime import datetime

# 尝试导入pandas
try:
    import pandas as pd
    has_pandas = True
except ImportError:
    print("警告: pandas库未安装，将无法处理Excel文件")
    has_pandas = False

# 配置
QWEN_API_URL = os.getenv("QWEN_API_URL", "http://192.168.100.74:8007/v1/chat/completions")
QWEN_API_KEY = os.getenv("QWEN_API_KEY", "")
QWEN_MODEL_NAME = os.getenv("QWEN_MODEL_NAME", "Qwen3.5-35B")
OUTPUT_FOLDER = "./outputs"

# 确保输出目录存在
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

def read_file(file_path):
    """读取文件内容，支持Excel和文本文件"""
    try:
        # 检查文件扩展名
        ext = os.path.splitext(file_path)[1].lower()
        
        if ext in ['.xlsx', '.xls']:
            if not has_pandas:
                print("错误: 处理Excel文件需要pandas库")
                return None
            
            # 读取Excel文件
            print(f"读取Excel文件: {file_path}")
            df = pd.read_excel(file_path)
            
            # 打印DataFrame信息
            print(f"Excel文件行数: {len(df)}")
            print(f"Excel文件列名: {list(df.columns)}")
            
            # 检查列名
            if '技术项目' in df.columns and '指标要求及解释定义' in df.columns:
                # 构建内容为JSON数组
                content = []
                count = 0
                invalid_count = 0
                split_count = 0
                
                for index, row in df.iterrows():
                    tech_item = str(row['技术项目']).strip()
                    requirement = str(row['指标要求及解释定义']).strip()
                    
                    # 检查是否为有效数据
                    if tech_item and requirement and tech_item != 'nan' and requirement != 'nan':
                        # 检查是否包含多个要求（通过换行符或编号识别）
                        if '\n' in requirement or any(f"{i}、" in requirement for i in range(1, 10)):
                            # 尝试拆分多个要求
                            requirements = []
                            
                            # 按换行符拆分
                            lines = requirement.split('\n')
                            
                            for line in lines:
                                line = line.strip()
                                if line:
                                    # 检查是否以数字+顿号开头
                                    import re
                                    match = re.match(r'^\d+、', line)
                                    if match:
                                        # 提取要求内容
                                        req_content = line[match.end():].strip()
                                        if req_content:
                                            requirements.append(req_content)
                                            split_count += 1
                                    else:
                                        # 非编号行，作为单独要求
                                        requirements.append(line)
                                        split_count += 1
                            
                            # 如果拆分成功，添加多个需求项
                            if requirements:
                                for req in requirements:
                                    content.append({
                                        "技术项目": tech_item,
                                        "指标要求及解释定义": req
                                    })
                                    count += 1
                            else:
                                # 拆分失败，作为单个需求项
                                content.append({
                                    "技术项目": tech_item,
                                    "指标要求及解释定义": requirement
                                })
                                count += 1
                        else:
                            # 单个要求，直接添加
                            content.append({
                                "技术项目": tech_item,
                                "指标要求及解释定义": requirement
                            })
                            count += 1
                    else:
                        invalid_count += 1
                        print(f"第 {index+1} 行数据无效: 技术项目='{tech_item}', 指标要求及解释定义='{requirement}'")
                
                print(f"有效数据行数: {count}")
                print(f"无效数据行数: {invalid_count}")
                print(f"拆分的需求项数: {split_count}")
                return json.dumps(content, ensure_ascii=False)
            else:
                print("错误: Excel文件缺少必要的列名")
                return None
        else:
            # 读取文本文件
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
            return content
    except Exception as e:
        print(f"读取文件失败: {str(e)}")
        return None

def extract_numbers(text):
    """从文本中提取数字"""
    import re
    numbers = re.findall(r'\d+\.?\d*', text)
    return [float(num) for num in numbers]

def compare_numbers(standard_text, new_text):
    """比较标准文档和新需求文档中的数字"""
    standard_numbers = extract_numbers(standard_text)
    new_numbers = extract_numbers(new_text)
    
    if not standard_numbers or not new_numbers:
        return None, ""
    
    # 假设第一个数字是关键数值
    standard_num = standard_numbers[0]
    new_num = new_numbers[0]
    
    # 检查是否有比较运算符
    import re
    standard_ops = re.findall(r'(≥|≤|>|<|=)', standard_text)
    new_ops = re.findall(r'(≥|≤|>|<|=)', new_text)
    
    # 检查是否有多个数字，可能导致判断困难
    if len(standard_numbers) > 1 or len(new_numbers) > 1:
        return "澄清", "存在多个数字，难以判断具体比较对象"
    
    # 默认比较逻辑
    if '≥' in standard_ops or '>' in standard_ops:
        if new_num >= standard_num:
            return "响应", f"标准要求≥{standard_num}，新需求为{new_num}，符合要求"
        else:
            return "偏离", f"标准要求≥{standard_num}，新需求为{new_num}，不符合要求"
    elif '≤' in standard_ops or '<' in standard_ops:
        if new_num <= standard_num:
            return "响应", f"标准要求≤{standard_num}，新需求为{new_num}，符合要求"
        else:
            return "偏离", f"标准要求≤{standard_num}，新需求为{new_num}，不符合要求"
    else:
        # 没有明确运算符，默认认为是等于
        if abs(new_num - standard_num) < 0.001:
            return "响应", f"标准要求为{standard_num}，新需求为{new_num}，符合要求"
        else:
            return "偏离", f"标准要求为{standard_num}，新需求为{new_num}，不符合要求"

def call_model(standard_content, new_content, params):
    """调用模型API进行文档比对"""
    try:
        # 解析新需求文档的JSON数组
        new_content_list = json.loads(new_content)
        print(f"新需求文档包含 {len(new_content_list)} 个需求项")
        
        # 解析标准文档的JSON数组
        standard_content_list = json.loads(standard_content)
        print(f"标准文档包含 {len(standard_content_list)} 个需求项")
        
        # 构建技术项目到标准内容的映射
        standard_tech_map = {}
        for item in standard_content_list:
            tech_item = item.get('技术项目', '')
            if tech_item not in standard_tech_map:
                standard_tech_map[tech_item] = []
            standard_tech_map[tech_item].append(item.get('指标要求及解释定义', ''))
        
        # 逐个处理每个需求项
        result = []
        for i, item in enumerate(new_content_list):
            print(f"处理第 {i+1} 个需求项...")
            
            tech_item = item.get('技术项目', '')
            new_requirement = item.get('指标要求及解释定义', '')
            
            # 构建结果对象
            item_result = {
                "需求项内容": f"{tech_item}: {new_requirement}",
                "判断结果": "响应",  # 默认为响应
                "偏离备注": "",
                "标准文档对应内容": "",
                "新需求文档具体内容": f"{tech_item}: {new_requirement}"
            }
            
            # 检查标准文档中是否有对应技术项目
            if tech_item in standard_tech_map:
                # 构建标准文档对应内容
                standard_content_match = []
                for standard_req in standard_tech_map[tech_item]:
                    standard_content_match.append(f"{tech_item}: {standard_req}")
                item_result['标准文档对应内容'] = '; '.join(standard_content_match)
                
                # 比较数字
                standard_text = '; '.join(standard_tech_map[tech_item])
                compare_result, compare_note = compare_numbers(standard_text, new_requirement)
                if compare_result:
                    item_result['判断结果'] = compare_result
                    item_result['偏离备注'] = compare_note
                else:
                    # 无法提取数字，默认为响应
                    pass
            else:
                # 标准文档中没有对应技术项目，默认为响应
                pass
            
            result.append(item_result)
            print(f"第 {i+1} 个需求项处理完成，判断结果: {item_result['判断结果']}")
        
        # 检查新需求中有但标准文档中没有的技术项目
        for i, item in enumerate(new_content_list):
            tech_item = item.get('技术项目', '')
            if tech_item not in standard_tech_map:
                # 新需求中有但标准文档中没有的技术项目，判定为偏离
                item_result = result[i]
                item_result['判断结果'] = "偏离"
                item_result['偏离备注'] = "标准文档中不存在该技术项目，但新需求中存在"
                print(f"更新技术项目: {tech_item}，判断结果: 偏离")
        
        print(f"所有需求项处理完成，共 {len(result)} 个需求项")
        return result
    
    except json.JSONDecodeError as e:
        print(f"解析新需求文档JSON失败: {str(e)}")
        return [{
            "需求项内容": "解析失败",
            "判断结果": "澄清",
            "偏离备注": "JSON解析失败",
            "标准文档对应内容": "",
            "新需求文档具体内容": ""
        }]
    except Exception as e:
        print(f"其他错误: {str(e)}")
        return [{
            "需求项内容": "处理失败",
            "判断结果": "澄清",
            "偏离备注": f"处理错误: {str(e)}",
            "标准文档对应内容": "",
            "新需求文档具体内容": ""
        }]

def save_result(result, standard_path, new_path):
    """保存比对结果"""
    # 生成结果文件名
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    result_file = os.path.join(OUTPUT_FOLDER, f"comparison_result_{timestamp}.json")
    excel_file = os.path.join(OUTPUT_FOLDER, f"comparison_result_{timestamp}.xlsx")
    
    # 统计结果
    total_items = len(result)
    response_items = len([item for item in result if item.get("判断结果") == "响应"])
    deviated_items = len([item for item in result if item.get("判断结果") == "偏离"])
    clarify_items = len([item for item in result if item.get("判断结果") == "澄清"])
    
    # 构建结果数据
    result_data = {
        "timestamp": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        "standard_document": standard_path,
        "new_document": new_path,
        "result": result,
        "summary": {
            "total_items": total_items,
            "response_items": response_items,
            "deviated_items": deviated_items,
            "clarify_items": clarify_items
        }
    }
    
    # 保存JSON结果
    try:
        with open(result_file, 'w', encoding='utf-8', errors='ignore') as f:
            json.dump(result_data, f, ensure_ascii=False, indent=2)
        print(f"比对结果已保存到: {result_file}")
    except Exception as e:
        print(f"保存JSON结果失败: {str(e)}")
    
    # 保存XLSX结果
    try:
        if has_pandas:
            import pandas as pd
            # 转换结果为DataFrame
            df = pd.DataFrame(result)
            # 保存为Excel文件
            df.to_excel(excel_file, index=False)
            print(f"比对结果已保存到: {excel_file}")
        else:
            print("警告: pandas库未安装，无法生成Excel文件")
    except Exception as e:
        print(f"保存Excel结果失败: {str(e)}")
    
    return result_file

def main():
    """主函数"""
    print("=== 文档比对脚本 ===")
    print(f"输出目录: {os.path.abspath(OUTPUT_FOLDER)}")
    
    # 硬编码文件路径
    standard_path = r"C:\Users\ATWER\Desktop\doc_compare\standard\标准-1 TOPCon印刷段技术表-V250901.xlsx"
    new_path = r"C:\Users\ATWER\Desktop\doc_compare\验证文件\验证-印刷线技术表TOP.xlsx"
    
    print(f"标准文档路径: {standard_path}")
    print(f"新需求文档路径: {new_path}")
    
    # 检查文件是否存在
    if not os.path.exists(standard_path):
        print(f"标准文档不存在: {standard_path}")
        return
    
    if not os.path.exists(new_path):
        print(f"新需求文档不存在: {new_path}")
        return
    
    # 读取文件内容
    print("\n读取文件内容...")
    standard_content = read_file(standard_path)
    if not standard_content:
        return
    
    new_content = read_file(new_path)
    if not new_content:
        return
    
    # 检查文件内容是否为二进制数据（排除Excel文件）
    ext_standard = os.path.splitext(standard_path)[1].lower()
    ext_new = os.path.splitext(new_path)[1].lower()
    
    if standard_content.startswith('PK\x03\x04') and ext_standard not in ['.xlsx', '.xls']:
        print("标准文档为二进制格式，无法直接读取")
        return
    
    if new_content.startswith('PK\x03\x04') and ext_new not in ['.xlsx', '.xls']:
        print("新需求文档为二进制格式，无法直接读取")
        return
    
    print(f"标准文档长度: {len(standard_content)} 字符")
    print(f"新需求文档长度: {len(new_content)} 字符")
    
    # 打印前500个字符以检查JSON格式
    print("\n标准文档内容预览:")
    print(standard_content[:500] + ("..." if len(standard_content) > 500 else ""))
    print("\n新需求文档内容预览:")
    print(new_content[:500] + ("..." if len(new_content) > 500 else ""))
    
    # 比对参数
    params = {
        "similarity_threshold": 0.8,
        "output_granularity": "细粒度",
        "loyalty_to_original": 0.9
    }
    
    # 调用模型进行比对
    print("\n开始文档比对...")

    result = call_model(standard_content, new_content, params)
    
    if result:
        print(f"\n比对完成，共比对 {len(result)} 个需求项")
        
        # 保存结果
        save_result(result, standard_path, new_path)
        
        # 打印结果摘要
        print("\n比对结果摘要:")
        print(f"总需求项数: {len(result)}")
        print(f"响应需求项数: {len([item for item in result if item.get('判断结果') == '响应'])}")
        print(f"偏离需求项数: {len([item for item in result if item.get('判断结果') == '偏离'])}")
        print(f"澄清需求项数: {len([item for item in result if item.get('判断结果') == '澄清'])}")
    else:
        print("\n比对失败")

if __name__ == "__main__":
    main()
