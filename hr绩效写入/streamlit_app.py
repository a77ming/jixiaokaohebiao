import streamlit as st
import pandas as pd
from openpyxl import load_workbook
import shutil
import os
import requests
import json
from datetime import datetime
import time
import zipfile
from io import BytesIO

# 页面配置
st.set_page_config(
    page_title="绩效考核表生成器",
    page_icon="📊",
    layout="wide"
)

# 配置
API_URL = "https://yunwu.ai/v1"
API_KEY = "sk-JiDUxeYDc9EnJ5Gmni1tYOvucP8o8WNmY78dvnV8lQq0wKW7"
MODEL = "deepseek-chat"

def get_ai_summary(performance_items, person_name):
    """使用AI总结考核项目的关键目标"""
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
                lines = [line.strip() for line in content.split('\n') if line.strip()]
                summaries = []
                
                for line in lines[:len(performance_items)]:
                    clean_line = line.replace('1.', '').replace('2.', '').replace('3.', '').replace('4.', '').replace('5.', '').replace('6.', '').strip()
                    if clean_line:
                        summaries.append(clean_line[:12])
                
                while len(summaries) < len(performance_items):
                    summaries.append("完成既定目标")
                    
                return summaries[:len(performance_items)]
                    
    except Exception as e:
        st.error(f"AI总结出错: {e}")
    
    # 返回默认目标
    default_goals = ["提升工作效率", "完成既定目标", "优化工作流程", "达成业绩指标", "提高服务质量"]
    return [default_goals[i % len(default_goals)] for i in range(len(performance_items))]

def process_performance_data(data_file, template_file, exam_month, use_ai):
    """处理绩效数据并生成考核表"""
    
    # 月份映射
    month_to_chinese = {
        1: '一', 2: '二', 3: '三', 4: '四', 5: '五', 6: '六',
        7: '七', 8: '八', 9: '九', 10: '十', 11: '十一', 12: '十二'
    }
    
    # 读取数据
    df = pd.read_excel(data_file)
    
    # 创建临时目录
    output_dir = "temp_output"
    os.makedirs(output_dir, exist_ok=True)
    
    generated_files = []
    progress_bar = st.progress(0)
    status_text = st.empty()
    
    total_people = len(df.groupby("人员"))
    current_person = 0
    
    # 遍历每个人
    for name, group in df.groupby("人员"):
        current_person += 1
        progress = current_person / total_people
        progress_bar.progress(progress)
        status_text.text(f"正在处理: {name} ({current_person}/{total_people})")
        
        # 复制模板
        person_file = os.path.join(output_dir, f"{name}_绩效考核表.xlsx")
        shutil.copy(template_file, person_file)
        
        # 打开工作簿
        wb = load_workbook(person_file)
        ws = wb.active
        
        # 获取个人信息
        person_data = group.iloc[0]
        department = person_data['部门']
        position = person_data['职位'] if '职位' in person_data and pd.notna(person_data['职位']) else "员工"
        
        # 修改标题
        try:
            title_text = f"{position}{exam_month}月绩效考核表"
            for row in ws.iter_rows(min_row=1, max_row=3):
                for cell in row:
                    if cell.value and "绩效考核表" in str(cell.value):
                        cell.value = title_text
                        break
        except Exception as e:
            st.warning(f"标题更新失败: {e}")
        
        # 修改表头信息
        try:
            header_text = f"员工编号：________________        姓名：{name}        部门：{department}"
            ws.cell(row=2, column=1).value = header_text
        except Exception as e:
            st.warning(f"表头更新失败: {e}")
        
        # 收集考核项目
        performance_items = []
        weights = []
        
        for i in range(1, 7):
            item_col = f'考核项{i}'
            weight_col = f'占比{i}'
            
            if item_col in person_data and pd.notna(person_data[item_col]):
                performance_item = str(person_data[item_col])
                performance_items.append(performance_item)
                
                if weight_col in person_data and pd.notna(person_data[weight_col]):
                    weight = person_data[weight_col]
                    weights.append(weight)
                else:
                    weights.append(0)
        
        # 生成AI总结
        if performance_items and use_ai:
            ai_summaries = get_ai_summary(performance_items, name)
        else:
            ai_summaries = ["完成既定目标"] * len(performance_items)
        
        # 填入数据
        start_row = 5
        for i, (item, weight, summary) in enumerate(zip(performance_items, weights, ai_summaries)):
            current_row = start_row + i
            
            try:
                ws.cell(row=current_row, column=3).value = summary
                ws.cell(row=current_row, column=4).value = item
                weight_num = float(str(weight).replace('%', '')) if weight else 0
                ws.cell(row=current_row, column=5).value = weight_num
            except:
                pass
        
        # 保存文件
        wb.save(person_file)
        generated_files.append(person_file)
        
        if use_ai:
            time.sleep(0.5)  # AI请求间隔
    
    progress_bar.progress(1.0)
    status_text.text("✅ 所有文件生成完成！")
    
    return generated_files, output_dir

def create_zip_file(file_paths, output_dir):
    """创建ZIP文件"""
    zip_buffer = BytesIO()
    
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        for file_path in file_paths:
            file_name = os.path.basename(file_path)
            zip_file.write(file_path, file_name)
    
    zip_buffer.seek(0)
    return zip_buffer

# 主界面
def main():
    st.title("📊 绩效考核表生成器")
    st.markdown("---")
    
    # 侧边栏配置
    with st.sidebar:
        st.header("⚙️ 配置选项")
        
        # 月份选择
        month_options = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十', '十一', '十二']
        current_month_idx = datetime.now().month - 1
        selected_month = st.selectbox(
            "选择考核月份",
            month_options,
            index=current_month_idx
        )
        
        # AI选项
        use_ai = st.checkbox("使用AI生成关键目标", value=True)
        
        if use_ai:
            st.info("💡 AI将为每个考核项目生成简洁的关键目标")
        else:
            st.info("📝 将使用默认的目标描述")
    
    # 主要内容区域
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.subheader("📁 上传文件")
        
        # 上传人力资源数据文件
        data_file = st.file_uploader(
            "上传人力资源管理系统数据 (Excel)",
            type=['xlsx', 'xls'],
            help="包含员工信息和考核项目的Excel文件"
        )
        
        # 上传模板文件
        template_file = st.file_uploader(
            "上传绩效考核表模板 (Excel)",
            type=['xlsx', 'xls'],
            help="绩效考核表的Excel模板文件"
        )
    
    with col2:
        st.subheader("📋 文件预览")
        
        if data_file is not None:
            try:
                df_preview = pd.read_excel(data_file)
                st.write(f"**数据概览:** {len(df_preview)} 条记录")
                
                if '人员' in df_preview.columns:
                    unique_people = df_preview['人员'].nunique()
                    st.write(f"**员工数量:** {unique_people} 人")
                
                st.dataframe(df_preview.head(), use_container_width=True)
                
            except Exception as e:
                st.error(f"文件读取错误: {e}")
    
    # 生成按钮
    st.markdown("---")
    
    if st.button("🚀 生成绩效考核表", type="primary", use_container_width=True):
        if data_file is None or template_file is None:
            st.error("❌ 请先上传数据文件和模板文件")
            return
        
        try:
            # 保存上传的文件到临时位置
            with open("temp_data.xlsx", "wb") as f:
                f.write(data_file.getbuffer())
            
            with open("temp_template.xlsx", "wb") as f:
                f.write(template_file.getbuffer())
            
            # 处理数据
            with st.spinner("正在生成绩效考核表..."):
                generated_files, output_dir = process_performance_data(
                    "temp_data.xlsx", 
                    "temp_template.xlsx", 
                    selected_month, 
                    use_ai
                )
            
            # 创建ZIP文件
            zip_buffer = create_zip_file(generated_files, output_dir)
            
            # 提供下载
            st.success(f"✅ 成功生成 {len(generated_files)} 个绩效考核表！")
            
            st.download_button(
                label="📥 下载所有考核表 (ZIP)",
                data=zip_buffer,
                file_name=f"绩效考核表_{selected_month}月_{datetime.now().strftime('%Y%m%d')}.zip",
                mime="application/zip",
                use_container_width=True
            )
            
            # 清理临时文件
            try:
                os.remove("temp_data.xlsx")
                os.remove("temp_template.xlsx")
                for file_path in generated_files:
                    if os.path.exists(file_path):
                        os.remove(file_path)
                if os.path.exists(output_dir):
                    os.rmdir(output_dir)
            except:
                pass
                
        except Exception as e:
            st.error(f"❌ 生成过程中出现错误: {e}")
    
    # 使用说明
    with st.expander("📖 使用说明"):
        st.markdown("""
        ### 使用步骤：
        1. **上传数据文件**: 包含员工信息和考核项目的Excel文件
        2. **上传模板文件**: 绩效考核表的Excel模板
        3. **选择月份**: 设置考核月份
        4. **配置AI选项**: 选择是否使用AI生成关键目标
        5. **点击生成**: 系统将自动处理并生成所有员工的考核表
        6. **下载结果**: 下载包含所有考核表的ZIP文件
        
        ### 文件要求：
        - **数据文件**: 必须包含"人员"、"部门"等列，以及"考核项1-6"和"占比1-6"列
        - **模板文件**: Excel格式的绩效考核表模板
        
        ### 功能特点：
        - 🤖 **AI智能总结**: 自动为每个考核项目生成简洁的关键目标
        - 📊 **批量处理**: 一次性生成所有员工的个人考核表
        - 💾 **便捷下载**: 所有文件打包成ZIP，方便下载和分发
        """)

if __name__ == "__main__":
    main()