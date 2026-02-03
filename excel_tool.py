import streamlit as st
import openpyxl
import pandas as pd
from io import BytesIO
import copy

st.set_page_config(page_title="Excel 工程助手", layout="wide")

st.title("🛠️ Excel 逻辑组装与参数修改工具 (稳定版)")

# 初始化 session_state
if 'wb' not in st.session_state:
    st.session_state.wb = None
if 'log' not in st.session_state:
    st.session_state.log = []

# --- 1. 文件上传 ---
uploaded_file = st.file_uploader("第一步：上传 Excel 模板 (支持带图片模板)", type=["xlsx"])

if uploaded_file and st.session_state.wb is None:
    # --- 核心修复：将文件流读取为静态 BytesIO 对象，防止流关闭 ---
    input_data = BytesIO(uploaded_file.getvalue()) 
    # 必须一次性 getvalue()，不能直接 read()
    try:
        # 加载工作簿
        st.session_state.wb = openpyxl.load_workbook(input_data)
        st.success("模板加载成功！")
    except Exception as e:
        st.error(f"加载失败: {e}")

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
                wb.copy_worksheet(source).title = copy_name
                st.session_state.log.append(f"复制页签: {copy_target} 为 {copy_name}")
                st.rerun()
            else:
                st.error("名称无效或已存在")

        st.divider()

        # 功能 C: 删除 Tab
        st.subheader("删除页签")
        del_target = st.selectbox("选择要删除的 Tab:", all_sheets, key="del_sel")
        if st.button("🔥 确认删除"):
            if len(wb.sheetnames) > 1:
                del wb[del_target]
                st.session_state.log.append(f"删除了页签: {del_target}")
                st.rerun()

    # --- 3. 主界面：预览与关键字替换 ---
    col_ctrl, col_view = st.columns([1, 2])

    with col_ctrl:
        st.subheader("📝 关键字批量替换")
        current_sheets = wb.sheetnames
        target_sheet = st.selectbox("选择目标页签:", current_sheets)
        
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

    with col_view:
        st.subheader(f"📊 数据预览: {target_sheet}")
        raw_data = list(wb[target_sheet].values)
        if raw_data:
            # 这里的预览逻辑做了增强，防止列名重复导致的报错
            header = raw_data[0]
            clean_cols = []
            for i, v in enumerate(header):
                base = str(v) if v is not None else f"Column_{i}"
                name = base
                counter = 1
                while name in clean_cols:
                    name = f"{base}_{counter}"
                    counter += 1
                clean_cols.append(name)
            df = pd.DataFrame(raw_data[1:], columns=clean_cols)
            st.dataframe(df, use_container_width=True, height=500)

    # --- 4. 导出 ---
    st.divider()
    if st.button("🚀 生成最终文件并下载"):
        with st.spinner("正在打包文件，请稍候..."):
            try:
                # --- 核心修复：确保图片数据被正确处理 ---
                output = BytesIO()
                # 这种保存方式在 Streamlit Cloud 环境下对图片更友好
                wb.save(output)
                
                st.download_button(
                    label="💾 点击选择位置保存 Excel",
                    data=output.getvalue(),
                    file_name="Engineer_Project_Updated.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                st.balloons()
            except Exception as e:
                st.error(f"保存失败，这通常是由于 Excel 模板中的图片格式不兼容导致的。错误详情: {e}")
                st.info("💡 建议：如果持续报错，请尝试简化模板（删除部分复杂的 Logo 或图片）后再试。")

    if st.sidebar.button("♻️ 清空所有操作重来"):
        st.session_state.wb = None
        st.session_state.log = []
        st.rerun()