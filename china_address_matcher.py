"""
China通讯作者地址匹配脚本 v2

功能：
1. 从源文件提取包含China的通讯作者信息
2. 与筛选文件匹配，补充地址信息
3. 按sheet对应匹配（france-france, germany-germany等）
"""

import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from collections import defaultdict

# 配置
SOURCE_FILES = ['cancer and immune.xlsx', 'ribo.xlsx']
FILTER_FILES = ['cancer and immune_output.xlsx', 'ribo_output.xlsx']
SHEETS = ['france', 'germany', 'italy', 'russia']

# 黄色高亮样式
YELLOW_FILL = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')


def parse_abbreviated_name(name_abbr):
    """
    解析简称姓名，如 'Tang, DL' -> ('Tang', 'DL')
    """
    if ',' in name_abbr:
        parts = name_abbr.split(',', 1)
        return parts[0].strip(), parts[1].strip()
    return name_abbr.strip(), ''


def match_abbreviated_to_full(abbr_name, full_names_str):
    """
    将简称姓名匹配到全称
    abbr_name: 如 'Tang, DL'
    full_names_str: 如 'Tang, Daolin; Chen, Xin; Kang, Rui'
    返回: 匹配到的全称，如 'Tang, Daolin'
    """
    if pd.isna(full_names_str) or pd.isna(abbr_name):
        return None
    
    surname, initials = parse_abbreviated_name(abbr_name)
    
    # 分割全称列表
    full_names = [n.strip() for n in str(full_names_str).split(';')]
    
    for full_name in full_names:
        if ',' not in full_name:
            continue
        full_surname, full_firstname = full_name.split(',', 1)
        full_surname = full_surname.strip()
        full_firstname = full_firstname.strip()
        
        # 匹配姓氏
        if full_surname.lower() != surname.lower():
            continue
        
        # 验证首字母匹配
        # 获取firstname的首字母（可能是多个词）
        firstname_parts = full_firstname.replace('-', ' ').split()
        firstname_initials = ''.join([p[0].upper() for p in firstname_parts if p])
        
        # 比较首字母
        if initials.upper() == firstname_initials:
            return full_name
        
        # 有时简称只有名字的第一个首字母
        if len(initials) == 1 and firstname_initials.startswith(initials.upper()):
            return full_name
    
    return None


def convert_name_format(name):
    """
    将 'Surname, Firstname' 转换为 'Firstname Surname'
    """
    if pd.isna(name) or ',' not in str(name):
        return str(name) if pd.notna(name) else ''
    
    parts = str(name).split(',', 1)
    surname = parts[0].strip()
    firstname = parts[1].strip() if len(parts) > 1 else ''
    
    return f"{firstname} {surname}".strip()


def extract_china_corresponding_authors(source_file, sheets):
    """
    从源文件提取包含China的通讯作者信息
    
    返回: List of dicts with keys: names, addresses, articles, source_file, sheet
    """
    results = []
    
    for sheet in sheets:
        try:
            df = pd.read_excel(source_file, sheet_name=sheet)
        except Exception as e:
            print(f"Warning: Cannot read sheet {sheet} from {source_file}: {e}")
            continue
        
        # 筛选包含China的行
        china_mask = df['Reprint Addresses'].str.contains('China', case=False, na=False)
        china_rows = df[china_mask]
        
        print(f"  {sheet}: Found {len(china_rows)} rows with China")
        
        for idx, row in china_rows.iterrows():
            reprint_addr = row['Reprint Addresses']
            full_names = row['Author Full Names']
            article_title = row['Article Title']
            
            if pd.isna(reprint_addr):
                continue
            
            # 解析通讯作者信息
            # 格式: AuthorAbbr (corresponding author), Address Info;
            pattern = r'([^;]+?)\s*\(corresponding author\)\s*,\s*([^;]+)'
            matches = re.findall(pattern, str(reprint_addr), re.IGNORECASE)
            
            # 收集每个作者的China地址
            author_china_addresses = defaultdict(list)
            
            for match in matches:
                author_abbr = match[0].strip()
                address = match[1].strip()
                
                # 只处理China地址
                if 'china' not in address.lower():
                    continue
                
                # 匹配全称
                full_name = match_abbreviated_to_full(author_abbr, full_names)
                if full_name:
                    # 转换姓名格式
                    converted_name = convert_name_format(full_name)
                    author_china_addresses[converted_name].append(address)
            
            # 为每个作者创建记录
            for name, addresses in author_china_addresses.items():
                results.append({
                    'names': name,
                    'addresses': '\n'.join(addresses),  # 使用换行符分隔多个地址
                    'articles': article_title if pd.notna(article_title) else '',
                    'source_file': source_file,
                    'sheet': sheet  # 保存sheet信息用于匹配
                })
    
    return results


def process_filter_file(filter_file, all_china_data, output_file, source_file_name):
    """
    处理筛选文件，添加China地址信息
    按sheet对应匹配
    """
    print(f"\nProcessing filter file: {filter_file}")
    
    # 读取筛选文件的所有sheets
    with pd.ExcelFile(filter_file) as xl:
        sheets_data = {}
        for sheet in SHEETS:
            if sheet in xl.sheet_names:
                sheets_data[sheet] = pd.read_excel(xl, sheet_name=sheet)
    
    # 创建输出文件（复制原文件格式）
    wb = load_workbook(filter_file)
    
    for sheet in SHEETS:
        if sheet not in sheets_data:
            continue
        
        # 只使用同一sheet的China数据进行匹配
        sheet_china_data = [d for d in all_china_data 
                           if d['source_file'] == source_file_name and d['sheet'] == sheet]
        
        # 创建查找字典：(name, article) -> addresses
        lookup = {}
        for item in sheet_china_data:
            key = (item['names'].lower().strip(), item['articles'].lower().strip())
            if key in lookup:
                # 合并地址
                existing = lookup[key]
                new_addrs = item['addresses'].split('\n')
                existing_addrs = existing.split('\n')
                all_addrs = list(set(existing_addrs + new_addrs))
                lookup[key] = '\n'.join(all_addrs)
            else:
                lookup[key] = item['addresses']
        
        df = sheets_data[sheet]
        ws = wb[sheet]
        
        # 填充Corresponding Author空值（向下填充）
        df['Corresponding Author'] = df['Corresponding Author'].ffill()
        
        # 找到最后一列，添加新列
        last_col = ws.max_column + 1
        ws.cell(row=1, column=last_col, value='China Addresses')
        
        matched_count = 0
        unmatched_count = 0
        
        # 遍历数据行（跳过标题行）
        for i, row in df.iterrows():
            excel_row = i + 2  # Excel行号（考虑标题行）
            
            author = str(row.get('Corresponding Author', '')).lower().strip() if pd.notna(row.get('Corresponding Author')) else ''
            article = str(row.get('Article Names', '')).lower().strip() if pd.notna(row.get('Article Names')) else ''
            
            key = (author, article)
            
            if key in lookup and author and article:
                # 匹配成功
                ws.cell(row=excel_row, column=last_col, value=lookup[key])
                matched_count += 1
            else:
                # 匹配失败
                if author and article:  # 只对有实际作者和文章的行标记
                    cell = ws.cell(row=excel_row, column=last_col, value='未找到匹配')
                    cell.fill = YELLOW_FILL
                    unmatched_count += 1
        
        print(f"  {sheet}: Matched {matched_count}, Unmatched {unmatched_count} (China data available: {len(sheet_china_data)})")
    
    # 保存输出文件
    wb.save(output_file)
    print(f"  Saved to: {output_file}")


def main():
    print("=" * 60)
    print("China通讯作者地址匹配脚本 v2")
    print("(按工作表对应匹配)")
    print("=" * 60)
    
    # 第一步：从源文件提取China通讯作者信息
    print("\n[Step 1] Extracting China corresponding authors from source files...")
    
    all_china_data = []
    
    for source_file in SOURCE_FILES:
        print(f"\nProcessing: {source_file}")
        china_data = extract_china_corresponding_authors(source_file, SHEETS)
        all_china_data.extend(china_data)
        print(f"  Total extracted: {len(china_data)} author-article pairs")
    
    print(f"\n总共提取: {len(all_china_data)} 条China通讯作者记录")
    
    # 保存提取的数据到中间文件（用于调试和验证）
    extracted_df = pd.DataFrame(all_china_data)
    extracted_df.to_excel('china_authors_extracted.xlsx', index=False)
    print("  中间数据已保存到: china_authors_extracted.xlsx")
    
    # 第二步：与筛选文件匹配（按工作表对应）
    print("\n[Step 2] Matching and adding addresses to filter files (by sheet)...")
    
    # 为每个筛选文件使用对应源文件的数据
    file_pairs = [
        ('cancer and immune_output.xlsx', 'cancer and immune.xlsx'),
        ('ribo_output.xlsx', 'ribo.xlsx')
    ]
    
    for filter_file, source_file in file_pairs:
        output_file = filter_file.replace('_output.xlsx', '_output_with_addresses.xlsx')
        process_filter_file(filter_file, all_china_data, output_file, source_file)
    
    print("\n" + "=" * 60)
    print("处理完成!")
    print("输出文件:")
    print("  - cancer and immune_output_with_addresses.xlsx")
    print("  - ribo_output_with_addresses.xlsx")
    print("=" * 60)


if __name__ == '__main__':
    main()
