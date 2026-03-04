import pandas as pd
import re
import os
import glob
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from datetime import datetime
import sys

def split_at_chinese_to_english_transition(text):
    """
    专门处理中文到英文的转换点
    规则：当中文句子以句号结束后，如果下一句是英文，就在这个句号处分割
    并且在分割后的段落之间保留空行
    """
    if not text or not text.strip():
        return []
    
    # 预处理：清理文本
    text = text.strip()
    
    # 定义分割模式：中文文本 + 句号 + 可选空白 + 英文字母开头
    pattern = r'(?<=[。！？])\s*([A-Za-z])'
    
    # 使用正则表达式的split功能
    segments = []
    last_end = 0
    
    # 找到所有匹配位置
    for match in re.finditer(pattern, text):
        # 匹配到的位置是英文字母的开始位置
        eng_start = match.start(1)
        
        # 获取前一个句号的位置
        for i in range(eng_start - 1, max(-1, eng_start - 10), -1):
            if i < 0 or i >= len(text):
                break
            if text[i] in '。！？':
                split_point = i + 1  # 在标点后分割
                break
        else:
            split_point = eng_start  # 如果没有找到标点，在英文字母前分割
        
        # 提取前一段
        if split_point > last_end:
            segment = text[last_end:split_point].strip()
            if segment:
                segments.append(segment)
            last_end = split_point
    
    # 添加最后一段
    if last_end < len(text):
        last_segment = text[last_end:].strip()
        if last_segment:
            segments.append(last_segment)
    
    return segments

def add_empty_lines_between_segments(segments):
    """
    在段落之间添加空行
    """
    if not segments:
        return []
    
    result = []
    for i, segment in enumerate(segments):
        result.append(segment)
        if i < len(segments) - 1:
            result.append("")  # 添加空行
    
    return result

def process_mixed_document(text):
    """
    处理整个文档，按照中英文过渡点分割
    """
    # 先按大段落分割（原文的空行）
    large_paragraphs = re.split(r'\n\s*\n', text.strip())
    
    all_segments = []
    
    for large_para in large_paragraphs:
        if not large_para.strip():
            continue
            
        # 在当前大段落内进行中英文分割
        segments = split_at_chinese_to_english_transition(large_para)
        
        if segments:
            # 在段落后添加空行
            segments_with_spaces = add_empty_lines_between_segments(segments)
            all_segments.extend(segments_with_spaces)
        else:
            # 如果没有找到分割点，保留原段落
            all_segments.append(large_para.strip())
            all_segments.append("")  # 添加空行
    
    # 移除最后的空行
    if all_segments and all_segments[-1] == "":
        all_segments = all_segments[:-1]
    
    return all_segments

def analyze_segment(segment):
    """
    分析段落特征
    """
    if not segment or segment.strip() == "":
        return "空行", ""
    
    content = segment.strip()
    
    # 检查是否以中文标点结尾
    ends_with_chinese_punct = bool(re.search(r'[。！？]$', content))
    
    # 检查是否以英文字母开头
    starts_with_english = bool(re.match(r'^[A-Za-z]', content.strip()))
    
    # 统计中英文字符
    chinese_chars = re.findall(r'[\u4e00-\u9fff]', content)
    english_chars = re.findall(r'[A-Za-z]', content)
    
    chinese_count = len(chinese_chars)
    english_count = len(english_chars)
    
    # 判断类型
    if chinese_count > 0 and english_count == 0:
        seg_type = "纯中文"
    elif english_count > 0 and chinese_count == 0:
        seg_type = "纯英文"
    elif chinese_count > 0 and english_count > 0:
        seg_type = "混合"
    else:
        seg_type = "其他"
    
    return seg_type, f"中文{chinese_count}字/英文{english_count}字/以中文标点结尾:{ends_with_chinese_punct}"

def save_to_excel_with_empty_lines(segments, output_file, original_filename):
    """
    保存分割结果到Excel，保留空行
    """
    if not segments:
        print(f"  ✗ 没有内容可保存: {original_filename}")
        return None
    
    # 创建DataFrame
    data = []
    for idx, segment in enumerate(segments, 1):
        if segment == "":
            # 空行
            data.append({
                '行号': idx,
                '类型': '空行',
                '段落内容': '(空行)',
                '特征': '段落分隔',
                '长度': 0
            })
        else:
            seg_type, features = analyze_segment(segment)
            data.append({
                '行号': idx,
                '类型': seg_type,
                '段落内容': segment,
                '特征': features,
                '长度': len(segment.strip())
            })
    
    df = pd.DataFrame(data)
    
    # 保存到Excel
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # 主工作表
        df.to_excel(writer, index=False, sheet_name='分割结果')
        
        # 获取worksheet
        workbook = writer.book
        worksheet = writer.sheets['分割结果']
        
        # 设置列宽
        column_widths = {
            'A': 8,   # 行号
            'B': 10,  # 类型
            'C': 100, # 段落内容
            'D': 40,  # 特征
            'E': 10   # 长度
        }
        
        for col, width in column_widths.items():
            worksheet.column_dimensions[col].width = width
        
        # 设置样式
        for row in worksheet.iter_rows(min_row=2, max_row=len(df)+1):
            for cell in row:
                if cell.column == 3:  # 段落内容列
                    cell.alignment = Alignment(wrapText=True, vertical='top')
                    
                    # 获取当前行的类型
                    row_type = df.at[cell.row-2, '类型']
                    
                    # 根据类型设置字体
                    if row_type == '纯中文':
                        cell.font = Font(name='微软雅黑', size=11, color="000000")
                    elif row_type == '纯英文':
                        cell.font = Font(name='Calibri', size=11, color="0000FF")
                    elif row_type == '混合':
                        cell.font = Font(name='微软雅黑', size=11, color="008000")
                    elif row_type == '空行':
                        cell.font = Font(name='Calibri', size=8, color="808080")
                else:
                    cell.alignment = Alignment(vertical='center', horizontal='center')
                
                # 空行设置特殊背景
                if df.at[cell.row-2, '类型'] == '空行':
                    cell.fill = PatternFill(start_color="F0F0F0", end_color="F0F0F0", fill_type="solid")
        
        # 设置标题行样式
        for cell in worksheet[1]:
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.font = Font(bold=True, size=12)
        
        # 创建统计工作表
        if len(df[df['类型'] != '空行']) > 0:
            type_stats = df[df['类型'] != '空行']['类型'].value_counts().reset_index()
            type_stats.columns = ['类型', '数量']
            type_stats['占比'] = (type_stats['数量'] / type_stats['数量'].sum() * 100).round(1)
            
            type_stats.to_excel(writer, index=False, sheet_name='类型统计')
        
        # 创建摘要工作表
        summary_data = {
            '项目': [
                '原始文件名',
                '处理时间',
                '总行数',
                '实际段落数',
                '空行数',
                '总字符数',
                '中文字符数',
                '英文字符数'
            ],
            '值': [
                original_filename,
                datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                len(df),
                len(df[df['类型'] != '空行']),
                len(df[df['类型'] == '空行']),
                df['长度'].sum(),
                df[df['类型'].isin(['纯中文', '混合'])]['长度'].sum(),
                df[df['类型'].isin(['纯英文', '混合'])]['长度'].sum()
            ]
        }
        
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, index=False, sheet_name='处理摘要')
    
    return df

def process_single_file(input_file, output_dir=None):
    """
    处理单个文件
    """
    try:
        # 读取文件
        with open(input_file, 'r', encoding='utf-8') as f:
            text = f.read()
        
        filename = os.path.basename(input_file)
        print(f"处理文件: {filename}")
        print(f"  文件大小: {len(text):,} 字符")
        
        # 处理文本
        segments = process_mixed_document(text)
        
        if not segments:
            print(f"  ✗ 未能分割出任何段落")
            return None
        
        # 生成输出文件名
        if output_dir is None:
            output_dir = os.path.dirname(input_file)
        
        base_name = os.path.splitext(filename)[0]
        output_file = os.path.join(output_dir, f"{base_name}_分割结果.xlsx")
        
        # 保存到Excel
        df = save_to_excel_with_empty_lines(segments, output_file, filename)
        
        if df is not None:
            # 显示简要统计
            non_empty = df[df['类型'] != '空行']
            print(f"  ✓ 处理完成")
            print(f"    输出文件: {output_file}")
            print(f"    总行数: {len(df)} (段落: {len(non_empty)}, 空行: {len(df) - len(non_empty)})")
            
            # 显示段落类型统计
            if len(non_empty) > 0:
                type_counts = non_empty['类型'].value_counts()
                for type_name, count in type_counts.items():
                    percentage = (count / len(non_empty) * 100)
                    print(f"    {type_name}: {count} 段 ({percentage:.1f}%)")
        
        return df
    
    except UnicodeDecodeError:
        print(f"  ✗ 编码错误: 请确保文件是UTF-8编码")
        return None
    except Exception as e:
        print(f"  ✗ 处理出错: {e}")
        return None

def process_all_txt_files(folder_path=None, output_dir=None):
    """
    处理指定文件夹内所有txt文件
    """
    # 确定文件夹路径
    if folder_path is None:
        folder_path = os.getcwd()  # 当前目录
    
    if not os.path.exists(folder_path):
        print(f"错误: 文件夹不存在: {folder_path}")
        return
    
    # 确定输出目录
    if output_dir is None:
        output_dir = folder_path
    
    # 创建输出目录（如果不存在）
    os.makedirs(output_dir, exist_ok=True)
    
    # 查找所有txt文件
    txt_files = glob.glob(os.path.join(folder_path, "*.txt"))
    
    if not txt_files:
        print(f"在 '{folder_path}' 中没有找到txt文件")
        return
    
    print("=" * 60)
    print("中英文分割工具 - 批量处理模式")
    print("=" * 60)
    print(f"处理目录: {folder_path}")
    print(f"输出目录: {output_dir}")
    print(f"找到 {len(txt_files)} 个txt文件")
    print("=" * 60)
    
    # 处理统计
    success_count = 0
    failed_count = 0
    
    # 处理每个文件
    for i, txt_file in enumerate(txt_files, 1):
        print(f"\n[{i}/{len(txt_files)}] ", end="")
        result = process_single_file(txt_file, output_dir)
        
        if result is not None:
            success_count += 1
        else:
            failed_count += 1
    
    # 生成处理报告
    print("\n" + "=" * 60)
    print("批量处理完成")
    print("=" * 60)
    print(f"成功处理: {success_count} 个文件")
    print(f"处理失败: {failed_count} 个文件")
    
    if success_count > 0:
        # 生成汇总报告
        report_file = os.path.join(output_dir, f"批量处理报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
        with open(report_file, 'w', encoding='utf-8') as f:
            f.write(f"中英文分割处理报告\n")
            f.write(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"处理目录: {folder_path}\n")
            f.write(f"输出目录: {output_dir}\n")
            f.write(f"处理文件总数: {len(txt_files)}\n")
            f.write(f"成功处理: {success_count}\n")
            f.write(f"处理失败: {failed_count}\n")
            f.write("\n处理的文件列表:\n")
            
            for txt_file in txt_files:
                filename = os.path.basename(txt_file)
                f.write(f"  - {filename}\n")
        
        print(f"\n处理报告已保存: {report_file}")
    
    print("\n按回车键退出...")
    input()

def main():
    """
    主函数 - 直接运行，处理当前文件夹内的所有txt文件
    """
    print("正在启动中英文分割工具...")
    
    # 获取当前工作目录
    current_dir = os.getcwd()
    
    # 直接处理当前目录下的所有txt文件
    process_all_txt_files(current_dir, current_dir)

# 如果从命令行运行
if __name__ == "__main__":
    # 检查是否指定了文件夹路径
    if len(sys.argv) > 1:
        folder_path = sys.argv[1]
        if os.path.exists(folder_path):
            process_all_txt_files(folder_path, folder_path)
        else:
            print(f"错误: 指定的文件夹不存在: {folder_path}")
            print(f"使用方法: python {sys.argv[0]} [文件夹路径]")
            print("如果没有指定路径，将处理当前文件夹")
            input("按回车键退出...")
    else:
        # 没有指定路径，处理当前文件夹
        main()