# 数字模式题目规律分析脚本
import re
from collections import defaultdict, Counter
import openpyxl

def analyze_number_patterns():
    """分析所有数字模式题目的规律"""
    
    # 加载数据
    wb = openpyxl.load_workbook('硬盒包装失效模式.xlsx')
    ws = wb.active
    
    data = []
    for row in range(2, ws.max_row + 1):
        id_val = ws.cell(row=row, column=1).value
        failure_mode = ws.cell(row=row, column=2).value
        importance = ws.cell(row=row, column=3).value
        description = ws.cell(row=row, column=4).value
        
        if id_val and failure_mode and importance and description:
            data.append({
                "id": int(id_val),
                "failure_mode": str(failure_mode).strip(),
                "importance": str(importance).strip(),
                "description": str(description).strip()
            })
    
    # 筛选包含数字的题目
    number_questions = []
    for item in data:
        if re.search(r'\d', item['description']):
            numbers = re.findall(r'\d+(?:\.\d+)?', item['description'])
            number_questions.append({
                **item,
                'numbers': numbers
            })
    
    print(f"总共找到 {len(number_questions)} 个数字模式题目")
    print("="*50)
    
    # 分析规律
    analyze_patterns(number_questions)

def analyze_patterns(questions):
    """分析数字规律"""
    
    # 1. 按失效模式分类分析
    print("\n1. 按失效模式分类的数字规律：")
    print("-" * 30)
    
    mode_numbers = defaultdict(list)
    for q in questions:
        mode_numbers[q['failure_mode']].extend(q['numbers'])
    
    for mode, numbers in mode_numbers.items():
        if len(numbers) > 1:  # 只显示有多个数字的模式
            print(f"{mode}: {numbers}")
    
    # 2. 按重要程度分析数字分布
    print("\n2. 按重要程度分析数字分布：")
    print("-" * 30)
    
    importance_numbers = defaultdict(list)
    for q in questions:
        importance_numbers[q['importance']].extend([float(n) for n in q['numbers']])
    
    for importance, numbers in importance_numbers.items():
        if numbers:
            print(f"重要程度 {importance}:")
            print(f"  数字范围: {min(numbers)} - {max(numbers)}")
            print(f"  常见数字: {Counter(numbers).most_common(5)}")
    
    # 3. 分析数字类型规律
    print("\n3. 数字类型规律分析：")
    print("-" * 30)
    
    # 按数字大小分类
    small_numbers = []  # < 5
    medium_numbers = []  # 5-20
    large_numbers = []  # > 20
    
    for q in questions:
        for num in q['numbers']:
            num_val = float(num)
            if num_val < 5:
                small_numbers.append((q['failure_mode'], num, q['importance']))
            elif num_val <= 20:
                medium_numbers.append((q['failure_mode'], num, q['importance']))
            else:
                large_numbers.append((q['failure_mode'], num, q['importance']))
    
    print(f"小数字 (<5): {len(small_numbers)} 个")
    for item in small_numbers[:10]:  # 显示前10个
        print(f"  {item[0]}: {item[1]} ({item[2]})")
    
    print(f"\n中等数字 (5-20): {len(medium_numbers)} 个")
    for item in medium_numbers[:10]:
        print(f"  {item[0]}: {item[1]} ({item[2]})")
    
    print(f"\n大数字 (>20): {len(large_numbers)} 个")
    for item in large_numbers[:10]:
        print(f"  {item[0]}: {item[1]} ({item[2]})")
    
    # 4. 寻找特殊规律
    print("\n4. 特殊数字规律：")
    print("-" * 30)
    
    # 分析3mm规律
    three_mm_patterns = []
    for q in questions:
        if '3' in q['numbers'] and ('mm' in q['description'].lower() or '毫米' in q['description']):
            three_mm_patterns.append(q)
    
    if three_mm_patterns:
        print("3mm相关题目：")
        for q in three_mm_patterns:
            print(f"  {q['failure_mode']}: {q['description']} ({q['importance']})")
    
    # 分析其他常见数字
    all_numbers = []
    for q in questions:
        all_numbers.extend([float(n) for n in q['numbers']])
    
    number_freq = Counter(all_numbers)
    print(f"\n最常见的数字：")
    for num, count in number_freq.most_common(10):
        print(f"  {num}: 出现 {count} 次")

if __name__ == "__main__":
    analyze_number_patterns()
    