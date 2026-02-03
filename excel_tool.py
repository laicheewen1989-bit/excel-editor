import streamlit as st
import openpyxl
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Excel 工程助手", layout="wide")

# --- 界面标题 ---
st.title("🛠️ Excel 逻辑组装与参数修改工具")

# 初始化 session_state
if 'wb' not in st.session_state:
    st.session_state.wb = None
if 'log' not in st.session_state:
    st.session_state.log = []

# --- 1. 文件上传 ---
uploaded_file = st.file_uploader("第一步：上传 Excel 模板", type=["xlsx"])

if uploaded_file and st.session_state.wb is None:
    input_data = BytesIO(uploaded_file.read())
    st.session_state.wb = openpyxl.load_workbook(input_data)
    st.success("模板加载成功！")

if st.session_state.wb:
    wb = st.session_state.wb
    
    # --- 2. 侧边栏：Tab 管理功能 ---
    with st.sidebar:
        st.header("📂 Tab 页签管理")
        all_sheets = wb.sheetnames
        
        # 功能 A: 修改名称
        st.subheader("重命名页签")
        rename_target = st.selectbox("选择要改名的 Tab:", all_sheets, key="ren_sel")
        new_sheet_name = st.text_input("输入新名称:", key="ren_input")
        if st.button("确认重命名"):
            if new_sheet_name and new_sheet_name not in all_sheets:
                wb[rename_target].title = new_sheet_name
                st.session_state.log.append(f"重命名: {rename_target} -> {new_sheet_name}")
                st.rerun()
            else:
                st.error("名称无效或已存在")

        st.divider()

        # 功能 B: 复制 Tab
        st.subheader("复制页签")
        copy_target = st.selectbox("选择要复制的 Tab:", all_sheets, key="cp_sel")
        copy_name = st.text_input("复制后的新名称:", placeholder="例如: New_Tab_1")
        if st.button("执行复制"):
            if copy_name and copy_name not in all_sheets:
                source = wb[copy_target]
                new_sheet = wb.copy_worksheet(source)
                new_sheet.title = copy_name
                st.session_state.log.append(f"复制页签: {copy_target} 为 {copy_name}")
                st.rerun()
            else:
                st.error("名称无效或已存在")

        st.divider()

        # 功能 C: 删除 Tab
        st.subheader("删除页签")
        del_target = st.selectbox("选择要删除的 Tab:", all_sheets, key="del_sel")
        if st.button("🔥 确认删除", help="删除后无法撤销"):
            if len(wb.sheetnames) > 1:
                del wb[del_target]
                st.session_state.log.append(f"删除了页签: {del_target}")
                st.rerun()
            else:
                st.warning("必须至少保留一个页签")

    # --- 3. 主界面：预览与关键字替换 ---
    col_ctrl, col_view = st.columns([1, 2])

    with col_ctrl:
        st.subheader("📝 关键字批量替换")
        current_sheets = wb.sheetnames
        target_sheet = st.selectbox("选择目标页签进行修改:", current_sheets)
        
        old_val = st.text_input("待替换关键字 (Old):")
        new_val = st.text_input("新参数内容 (New):")
        
        if st.button("执行替换", use_container_width=True):
            if old_val and new_val:
                sheet = wb[target_sheet]
                count = 0
                for row in sheet.iter_rows():
                    for cell in row:
                        if cell.value and isinstance(cell.value, str):
                            if old_val in cell.value:
                                cell.value = cell.value.replace(old_val, new_val)
                                count += 1
                st.session_state.log.append(f"[{target_sheet}] 替换 {old_val}->{new_val} ({count}处)")
                st.rerun()

        st.divider()
        st.subheader("📜 最近操作记录")
        for log in st.session_state.log[-5:]: # 只显示最近5条
            st.caption(f"✅ {log}")

    with col_view:
        st.subheader(f"📊 数据预览: {target_sheet}")
        # 清洗数据用于预览
        raw_data = list(wb[target_sheet].values)
        if raw_data:
            clean_cols = [f"Col_{i}" if v is None else str(v) for i, v in enumerate(raw_data[0])]
            # 处理重复列名
            seen = {}
            final_cols = []
            for c in clean_cols:
                seen[c] = seen.get(c, 0) + 1
                final_cols.append(f"{c}_{seen[c]}" if seen[c] > 1 else c)
            
            df = pd.DataFrame(raw_data[1:], columns=final_cols)
            st.dataframe(df, use_container_width=True, height=500)
        else:
            st.write("该页签为空")

    # --- 4. 导出 ---
    st.divider()
    if st.button("🚀 生成最终文件并下载"):
        output = BytesIO()
        wb.save(output)
        st.download_button(
            label="💾 点击保存到本地",
            data=output.getvalue(),
            file_name="Engineer_Project_Updated.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    if st.sidebar.button("♻️ 清空所有操作重来"):
        st.session_state.wb = None
        st.session_state.log = []
        st.rerun()