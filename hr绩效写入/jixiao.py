import pandas as pd
from openpyxl import load_workbook
import shutil
import os
import requests
import json
from datetime import datetime
import time

# 配置
API_URL = "https://yunwu.ai/v1"
API_KEY = "sk-JiDUxeYDc9EnJ5Gmni1tYOvucP8o8WNmY78dvnV8lQq0wKW7"
MODEL = "deepseek-chat"

# 设置
USE_AI_SUMMARY = True  # 是否使用AI生成总结
AI_REQUEST_DELAY = 1.0   # AI请求间隔（秒）

# 文件路径
template_file = "张蕾_绩效考核表.xlsx"
data_file = "人力资源管理系统.xlsx"
output_dir = "个人绩效考核表"

def get_ai_summary(performance_items, person_name):
    """使用AI总结考核项目的关键目标"""
    if not USE_AI_SUMMARY:
        # 根据考核项目内容生成简单的目标总结
        summaries = []
        for item in performance_items:
            if "收入" in item or "流水" in item:
                summaries.append("达成收入目标")
            elif "培训" in item or "学习" in item:
                summaries.append("完成培训学习")
            elif "运营" in item or "维护" in item:
                summaries.append("优化运营效果")
            elif "创作" in item or "剪辑" in item:
                summaries.append("提升创作质量")
            elif "数据" in item or "分析" in item:
                summaries.append("完善数据分析")
            elif "社群" in item or "答疑" in item:
                summaries.append("提升服务质量")
            elif "拓展" in item or "商务" in item:
                summaries.append("扩大业务规模")
            else:
                summaries.append("完成既定目标")
        return summaries
    
    try:
        headers = {
            "Authorization": f"Bearer {API_KEY}",
            "Content-Type": "application/json"
        }
        
        items_text = "\n".join([f"{i+1}. {item}" for i, item in enumerate(performance_items)])
        
        prompt = f"""请为员工{person_name}的考核项目生成简洁的关键目标（每个10字以内）：

{items_text}

请直接返回目标列表，每行一个，不要其他格式："""
        
        data = {
            "model": MODEL,
            "messages": [
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.3,
            "max_tokens": 300
        }
        
        response = requests.post(f"{API_URL}/chat/completions", 
                               headers=headers, 
                               json=data, 
                               timeout=15)
        
        if response.status_code == 200:
            result = response.json()
            content = result.get('choices', [{}])[0].get('message', {}).get('content', '')
            
            if content:
                content = content.strip()
                # 简单解析返回的内容
                lines = [line.strip() for line in content.split('\n') if line.strip()]
                summaries = []
                
                for line in lines[:len(performance_items)]:
                    # 清理格式
                    clean_line = line.replace('1.', '').replace('2.', '').replace('3.', '').replace('4.', '').replace('5.', '').replace('6.', '').strip()
                    if clean_line:
                        summaries.append(clean_line[:12])  # 限制长度
                
                # 确保数量匹配
                while len(summaries) < len(performance_items):
                    summaries.append("完成既定目标")
                    
                return summaries[:len(performance_items)]
                    
        else:
            print(f"  AI请求失败: HTTP {response.status_code}")
            
    except requests.exceptions.Timeout:
        print(f"  AI请求超时")
    except Exception as e:
        print(f"  AI总结出错: {e}")
    
    # 返回默认目标
    default_goals = ["提升工作效率", "完成既定目标", "优化工作流程", "达成业绩指标", "提高服务质量"]
    return [default_goals[i % len(default_goals)] for i in range(len(performance_items))]

# 获取用户输入的月份
def get_month_input():
    """获取用户输入的考核月份"""
    # 中文数字映射
    chinese_months = {
        '一': '一', '二': '二', '三': '三', '四': '四', '五': '五', '六': '六',
        '七': '七', '八': '八', '九': '九', '十': '十', '十一': '十一', '十二': '十二'
    }
    
    # 数字到中文的映射
    month_to_chinese = {
        1: '一', 2: '二', 3: '三', 4: '四', 5: '五', 6: '六',
        7: '七', 8: '八', 9: '九', 10: '十', 11: '十一', 12: '十二'
    }
    
    current_month = datetime.now().month
    current_year = datetime.now().year
    current_chinese = month_to_chinese[current_month]
    print(f"\n📅 当前时间: {current_year}年{current_chinese}月")
    print("=" * 40)
    
    while True:
        month_input = input(f"请输入考核月份 (如：九、十、十一等，直接回车使用当前月份 {current_chinese}月): ").strip()
        
        if not month_input:  # 直接回车使用当前月份
            return current_chinese
        
        # 处理中文输入
        if month_input in chinese_months:
            return month_input
        
        # 处理数字输入
        try:
            month_num = int(month_input)
            if 1 <= month_num <= 12:
                return month_to_chinese[month_num]
            else:
                print("❌ 请输入1-12之间的数字或对应的中文")
        except ValueError:
            print("❌ 请输入有效的中文月份（如：九）或数字（如：9）")

# 获取考核月份
exam_month = get_month_input()
print(f"✅ 设置考核月份为: {exam_month}月")

# 创建输出文件夹
os.makedirs(output_dir, exist_ok=True)

# 读取总表
df = pd.read_excel(data_file)
print(f"📊 总表数据加载完成，共 {len(df)} 条记录")

print("开始生成个人绩效考核表...")

# 遍历每个人
for name, group in df.groupby("人员"):
    print(f"\n正在处理: {name}")
    
    # 复制一份模板
    person_file = os.path.join(output_dir, f"{name}_绩效考核表.xlsx")
    shutil.copy(template_file, person_file)

    # 打开复制后的模板
    wb = load_workbook(person_file)
    ws = wb.active
    
    # 获取个人信息
    person_data = group.iloc[0]  # 取第一行数据
    department = person_data['部门']
    position = person_data['职位'] if '职位' in person_data and pd.notna(person_data['职位']) else "员工"
    
    # 修改标题（第1行）- 使用职位和月份
    try:
        title_text = f"{position}{exam_month}月绩效考核表"
        # 查找标题单元格并更新
        for row in ws.iter_rows(min_row=1, max_row=3):
            for cell in row:
                if cell.value and "绩效考核表" in str(cell.value):
                    cell.value = title_text
                    print(f"  ✅ 标题已更新为: {title_text}")
                    break
    except Exception as e:
        print(f"  ⚠️ 标题更新失败: {e}")
    
    # 修改表头信息（第2行）
    try:
        # 直接修改第2行的表头信息
        header_text = f"员工编号：________________        姓名：{name}        部门：{department}"
        ws.cell(row=2, column=1).value = header_text
        print(f"  ✅ 表头信息已更新")
    except Exception as e:
        print(f"  ⚠️ 表头更新失败: {e}")
    
    # 收集考核项目和权重
    performance_items = []
    weights = []
    
    # 从数据中提取考核项目（考核项1-6）
    for i in range(1, 7):  # 考核项1到考核项6
        item_col = f'考核项{i}'
        weight_col = f'占比{i}'
        
        if item_col in person_data and pd.notna(person_data[item_col]):
            performance_item = str(person_data[item_col])
            performance_items.append(performance_item)
            
            # 获取对应的权重
            if weight_col in person_data and pd.notna(person_data[weight_col]):
                weight = person_data[weight_col]
                weights.append(weight)
            else:
                weights.append(0)
    
    print(f"  📋 找到 {len(performance_items)} 个考核项目")
    
    # 使用AI生成关键目标总结
    if performance_items:
        print(f"  🤖 正在为 {name} 生成AI总结...")
        ai_summaries = get_ai_summary(performance_items, name)
        
        # 填入考核内容（从第5行开始，对应模板中的数据行）
        start_row = 5
        
        for i, (item, weight, summary) in enumerate(zip(performance_items, weights, ai_summaries)):
            current_row = start_row + i
            
            # 安全地设置单元格值，处理合并单元格
            try:
                # C列：关键目标（AI生成的总结）
                cell_c = ws.cell(row=current_row, column=3)
                if hasattr(cell_c, 'value') and not isinstance(cell_c, type(ws.merged_cells)):
                    cell_c.value = summary
                else:
                    # 如果是合并单元格，尝试其他位置
                    ws.cell(row=current_row, column=2).value = f"目标: {summary}"
            except:
                pass
            
            try:
                # D列：考核标准（原始考核项目）
                cell_d = ws.cell(row=current_row, column=4)
                if hasattr(cell_d, 'value'):
                    cell_d.value = item
            except:
                pass
            
            try:
                # E列：权重
                cell_e = ws.cell(row=current_row, column=5)
                if hasattr(cell_e, 'value'):
                    weight_num = float(str(weight).replace('%', '')) if weight else 0
                    cell_e.value = weight_num
            except:
                pass
        
        print(f"  ✅ 已填入 {len(performance_items)} 个考核项目")
        
        # AI请求间隔，避免频率限制
        if USE_AI_SUMMARY:
            time.sleep(AI_REQUEST_DELAY)

    # 保存文件
    wb.save(person_file)
    print(f"  💾 {name} 的绩效考核表已保存")

print("\n🎉 所有个人绩效考核表已生成完成！")
print(f"📁 文件保存在: {output_dir} 文件夹中")
