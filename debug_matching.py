"""
检查ribo的匹配问题
"""
import pandas as pd

# 加载ribo提取数据
extracted = pd.read_excel('china_authors_extracted.xlsx')
ribo_extracted = extracted[extracted['source_file'].str.contains('ribo', case=False)]
print(f"=== Ribo China通讯作者 ===")
print(f"总记录数: {len(ribo_extracted)}")
print("\n作者列表:")
for i, row in ribo_extracted.iterrows():
    print(f"  - {row['names']}: {row['articles'][:40]}...")

# 加载ribo筛选文件
print("\n=== Ribo筛选文件作者 ===")
for sheet in ['france', 'germany', 'italy', 'russia']:
    df = pd.read_excel('ribo_output.xlsx', sheet_name=sheet)
    df['Corresponding Author'] = df['Corresponding Author'].ffill()
    authors = df['Corresponding Author'].dropna().unique()
    print(f"\n{sheet}: {len(authors)} 唯一作者")
    if len(authors) > 0:
        print(f"  前5个: {list(authors[:5])}")

# 手动检查交集
ribo_ext_authors = set(ribo_extracted['names'].str.lower().str.strip())
print(f"\n=== Ribo提取的作者 ===")
print(ribo_ext_authors)

for sheet in ['france', 'germany', 'italy']:
    df = pd.read_excel('ribo_output.xlsx', sheet_name=sheet)
    df['Corresponding Author'] = df['Corresponding Author'].ffill()
    filter_authors = set(df['Corresponding Author'].dropna().str.lower().str.strip())
    matching = ribo_ext_authors.intersection(filter_authors)
    print(f"\n{sheet} 匹配的作者: {matching}")
