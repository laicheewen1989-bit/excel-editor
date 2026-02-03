import streamlit as st
import openpyxl
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Excel 参数修改器", layout="wide")

st.title("🚀 Excel 关键字修改工具 (稳定版)")

if 'wb' not in st.session_state:
    st.session_state.wb = None
if 'log' not in st.session_state:
    st.session_state.log = []

uploaded_file = st.file_uploader("第一步：上传 Sample Excel 模板", type=["xlsx"])

if uploaded_file and st.session_state.wb is None:
    input_data = BytesIO(uploaded_file.read())
    st.session_state.wb = openpyxl.load_workbook(input_data)
    st.success("模板加载成功！")

if st.session_state.wb:
    wb = st.session_state.wb
    all_sheets = wb.sheetnames

    col_ctrl, col_view = st.columns([1, 2])

    with col_ctrl:
        st.subheader("🛠️ 修改操作")
        target_sheet = st.selectbox("选择要修改的页签 (Tab):", all_sheets)
        
        # --- 核心修复逻辑：处理重复和空的列名 ---
        data = list(wb[target_sheet].values)
        if data:
            # 如果有数据，尝试获取第一行作为标题
            raw_cols = data[0]
            # 处理逻辑：如果列名是空的或者是重复的，自动重命名为 Column_1, Column_2...
            clean_cols = []
            for i, val in enumerate(raw_cols):
                new_col_name = str(val) if val is not None else f"Empty_{i}"
                if new_col_name in clean_cols:
                    new_col_name = f"{new_col_name}_{i}"
                clean_cols.append(new_col_name)
            
            df_preview = pd.DataFrame(data[1:], columns=clean_cols)
        else:
            df_preview = pd.DataFrame()

        old_val = st.text_input("待替换的旧关键字:", placeholder="例如: FIT_23_102_01")
        new_val = st.text_input("替换后的新参数:", placeholder="例如: FIT_51_100_01")
        
        if st.button("执行修改", use_container_width=True):
            if old_val and new_val:
                sheet = wb[target_sheet]
                change_count = 0
                for row in sheet.iter_rows():
                    for cell in row:
                        if cell.value and isinstance(cell.value, str):
                            if old_val in cell.value:
                                cell.value = cell.value.replace(old_val, new_val)
                                change_count += 1
                
                st.session_state.log.append(f"[{target_sheet}] {old_val} -> {new_val} ({change_count}处)")
                st.rerun()

        st.divider()
        st.subheader("📜 修改记录")
        for item in st.session_state.log:
            st.caption(f"✅ {item}")

    with col_view:
        st.subheader(f"📊 当前页签预览: {target_sheet}")
        # 使用更宽松的 dataframe 显示方式
        st.dataframe(df_preview, use_container_width=True, height=600)
        st.info("💡 提示：预览中的 'Empty_x' 是为了防止报错生成的临时列名，不影响最终导出的 Excel。")

    st.divider()
    st.subheader("第二步：完成并导出")
    if st.button("生成最终下载文件"):
        try:
            output = BytesIO()
            wb.save(output)
            st.download_button(
                label="💾 点击选择位置保存 Excel",
                data=output.getvalue(),
                file_name="Updated_Project.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as e:
            st.error(f"保存出错: {e}")

    if st.sidebar.button("清空重来"):
        st.session_state.wb = None
        st.session_state.log = []
        st.rerun()