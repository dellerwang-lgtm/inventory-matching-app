# app.py
# 这是您的 Streamlit 网页应用主文件。
# V2 版: 使用 st.session_state 修复了下载后页面重置的问题。

import streamlit as st
import pandas as pd
import numpy as np
import datetime
import io
import os

# ==============================================================================
# 核心功能函数 (从您的 Colab 代码中直接移入)
# 这些函数负责所有的后端数据处理逻辑。
# ==============================================================================

def load_and_prepare_data(file_name, file_content):
    """
    从上传的 Excel 文件内容加载数据并进行预处理。
    返回两个DataFrame: 清理后的数据, 和被移除的数据。
    """
    st.write(f"▶️ [1/4] 开始加载和预处理数据...")
    try:
        df = pd.read_excel(io.BytesIO(file_content), engine='openpyxl')
        original_df = df.copy()
        st.write(f"   - 成功加载 {len(df)} 行原始数据。")

        # --- 数据清洗过程 ---
        date_col = 'Transaction Date'
        numeric_cols_to_check = ['Quantity(Inventory Unit)', 'Inventory After Transaction']
        
        for col in numeric_cols_to_check:
            if col in df.columns:
                df[col] = df[col].astype(str).str.replace(',', '', regex=False)
                df[col] = df[col].replace('', '0')

        df[date_col] = pd.to_datetime(df[date_col], errors='coerce')

        all_numeric_cols = ['Quantity(Inventory Unit)', 'Inventory After Transaction', 'Stock', 'Fulfilled_Qty', 'Original_Demand_Qty', 'Unfulfilled_Qty', 'Source_Qty_Remaining']
        for col in all_numeric_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')

        string_cols = [col for col in df.columns if col not in all_numeric_cols and col != date_col]
        for col in string_cols:
            if col in df.columns:
                df[col] = df[col].astype(str)

        # --- 分离有效和无效行 ---
        initial_rows = len(df)
        check_cols = ['Transaction Date', 'Quantity(Inventory Unit)', 'Inventory After Transaction']
        valid_rows_mask = df[check_cols].notna().all(axis=1)
        cleaned_df = df[valid_rows_mask].copy()
        removed_df = original_df[~valid_rows_mask].copy()
        final_rows = len(cleaned_df)

        if initial_rows > final_rows:
            st.warning(f"   - 发现 {initial_rows - final_rows} 行数据格式有问题，将被单独保存在 Debug 报告中。")
        
        st.write("   - 数据清洗和准备完成。")
        return cleaned_df, removed_df

    except Exception as e:
        st.error(f"❌ 加载和处理文件时发生错误: {e}")
        st.error("   请确保您上传的是一个有效的 Excel (.xlsx) 文件，并且包含必要的列。")
        return None, None

def create_logic_tables(df):
    """
    根据主数据框生成 stock, supply, demand 三张逻辑表。
    """
    st.write("▶️ [2/4] 正在根据规则生成三张逻辑表 (Stock, Supply, Demand)...")
    
    # --- Stock 表逻辑 ---
    cond_stock_1 = df['Order Type'].isin(["Production Order", "Sales Order", "Purchase Order"])
    cond_stock_2 = df['Transaction Type'] == 'Inventory Adjustment'
    stock_df = df[cond_stock_1 | cond_stock_2].copy()
    stock_df.sort_values(by=['Item', 'Order Type', 'Transaction Date', 'Inventory After Transaction'], ascending=[True, True, True, False], inplace=True)
    stock_df.drop_duplicates(subset=['Item', 'Order Type'], keep='first', inplace=True)
    conditions = [(stock_df['Transaction Type'] == 'Issue'), (stock_df['Transaction Type'] == 'Receipt'), (stock_df['Transaction Type'] == 'Inventory Adjustment') & (stock_df['Quantity(Inventory Unit)'] < 0), (stock_df['Transaction Type'] == 'Inventory Adjustment') & (stock_df['Quantity(Inventory Unit)'] > 0)]
    choices = [stock_df['Quantity(Inventory Unit)'] + stock_df['Inventory After Transaction'], stock_df['Inventory After Transaction'] - stock_df['Quantity(Inventory Unit)'], stock_df['Inventory After Transaction'] + stock_df['Quantity(Inventory Unit)'].abs(), stock_df['Inventory After Transaction'] - stock_df['Quantity(Inventory Unit)']]
    stock_df['Stock'] = np.select(conditions, choices, default=0)
    stock_df = stock_df[['Item', 'Transaction Date', 'Order Type', 'Transaction Type', 'Order', 'Stock', 'Packing Slip', 'unid']].copy()

    # --- Supply 表逻辑 ---
    cond_supply_1 = (df['Order Type'] == "Purchase Order") & (df['Transaction Type'] == "Receipt")
    cond_supply_2 = (df['Order Type'] == "Production Order") & (df['Transaction Type'] == "Receipt")
    cond_supply_3 = (df['Order Type'].isin(["Production Order", "Sales Order"])) & (df['Transaction Type'] == "Issue") & (df['Quantity(Inventory Unit)'] < 0)
    cond_supply_4 = (df['Transaction Type'] == "Inventory Adjustment") & (df['Quantity(Inventory Unit)'] > 0)
    supply_df = df[cond_supply_1 | cond_supply_2 | cond_supply_3 | cond_supply_4].copy()
    supply_df.loc[cond_supply_3, 'Quantity(Inventory Unit)'] = supply_df.loc[cond_supply_3, 'Quantity(Inventory Unit)'].abs()
    supply_df = supply_df[['Item', 'Transaction Date', 'Order Type', 'Transaction Type', 'Order', 'Quantity(Inventory Unit)', 'Packing Slip', 'unid']].copy()

    # --- Demand 表逻辑 ---
    cond_demand_1 = (df['Order Type'].isin(["Production Order", "Sales Order"])) & (df['Transaction Type'] == "Issue") & (df['Quantity(Inventory Unit)'] >= 0)
    cond_demand_2 = (df['Transaction Type'] == "Inventory Adjustment") & (df['Quantity(Inventory Unit)'] < 0)
    demand_df = df[cond_demand_1 | cond_demand_2].copy()
    demand_df.loc[cond_demand_2, 'Quantity(Inventory Unit)'] = demand_df.loc[cond_demand_2, 'Quantity(Inventory Unit)'].abs()
    demand_df = demand_df[['Item', 'Transaction Date', 'Order Type', 'Transaction Type', 'Order', 'Quantity(Inventory Unit)', 'Packing Slip', 'unid']].copy()
    
    st.write("   - 逻辑表生成完毕。")
    return stock_df, supply_df, demand_df

def run_fifo_matching(stock_df, supply_df, demand_df):
    """
    执行核心的 FIFO 库存匹配算法。
    """
    st.write("▶️ [3/4] 🚀 正在执行核心库存匹配 (FIFO)...")
    
    fulfillment_report_rows = []
    unfulfilled_demands = []
    all_items = demand_df['Item'].unique()
    
    # 使用 Streamlit 进度条提供反馈
    progress_bar = st.progress(0, text=f"处理中... 0 / {len(all_items)} 物料")

    for i, item in enumerate(all_items):
        item_demands = demand_df[demand_df['Item'] == item].sort_values(by='Transaction Date').copy()
        item_stock = stock_df[stock_df['Item'] == item].sort_values(by='Transaction Date').copy()
        item_supplies = supply_df[supply_df['Item'] == item].sort_values(by='Transaction Date').copy()
        stock_queue = item_stock.to_dict('records')
        supplies_queue = item_supplies.to_dict('records')

        for _, demand_row in item_demands.iterrows():
            demand_needed = demand_row['Quantity(Inventory Unit)']
            original_demand_qty = demand_needed
            if demand_needed > 0:
                for stock_record in stock_queue:
                    if demand_needed <= 0: break
                    if stock_record['Stock'] > 0 and demand_row['Transaction Date'] >= stock_record['Transaction Date']:
                        fulfilled_from_stock = min(demand_needed, stock_record['Stock'])
                        demand_needed -= fulfilled_from_stock
                        stock_record['Stock'] -= fulfilled_from_stock
                        fulfillment_report_rows.append({'Item': item,'Demand_Order': demand_row['Order'],'Demand_Date': demand_row['Transaction Date'],'Demand_Unid': demand_row['unid'],'Original_Demand_Qty': original_demand_qty,'Fulfilled_Qty': fulfilled_from_stock,'Fulfilled_From': "Stock",'Source_Order': stock_record['Order'],'Source_Order_Type': stock_record['Order Type'],'Source_Transaction_Type': stock_record['Transaction Type'],'Source_Date': stock_record['Transaction Date'],'Source_Qty_Remaining': stock_record['Stock'],'Source_Packing_Slip': stock_record['Packing Slip']})
            if demand_needed > 0:
                for supply_record in supplies_queue:
                    if demand_needed <= 0: break
                    if supply_record['Quantity(Inventory Unit)'] > 0 and supply_record['Transaction Date'] <= demand_row['Transaction Date']:
                        fulfilled_from_supply = min(demand_needed, supply_record['Quantity(Inventory Unit)'])
                        demand_needed -= fulfilled_from_supply
                        supply_record['Quantity(Inventory Unit)'] -= fulfilled_from_supply
                        fulfillment_report_rows.append({'Item': item,'Demand_Order': demand_row['Order'],'Demand_Date': demand_row['Transaction Date'],'Demand_Unid': demand_row['unid'],'Original_Demand_Qty': original_demand_qty,'Fulfilled_Qty': fulfilled_from_supply,'Fulfilled_From': "Supply",'Source_Order': supply_record['Order'],'Source_Order_Type': supply_record['Order Type'],'Source_Transaction_Type': supply_record['Transaction Type'],'Source_Date': supply_record['Transaction Date'],'Source_Qty_Remaining': supply_record['Quantity(Inventory Unit)'],'Source_Packing_Slip': supply_record['Packing Slip']})
            
            # V3.1 修复: 使用一个极小的阈值来判断是否还有剩余
            if demand_needed > 1e-9:
                unfulfilled_demands.append({'Item': item,'Demand_Order': demand_row['Order'],'Demand_Date': demand_row['Transaction Date'],'Original_Demand_Qty': original_demand_qty,'Unfulfilled_Qty': demand_needed})
        
        # 更新进度条
        progress_bar.progress((i + 1) / len(all_items), text=f"处理中... {i+1} / {len(all_items)} 物料")

    progress_bar.empty() # 处理完成后移除进度条
    st.write("   - 库存匹配算法执行完毕。")
    return pd.DataFrame(fulfillment_report_rows), pd.DataFrame(unfulfilled_demands)

def generate_report_excel(fulfillment_df, unfulfillment_df, debug_dfs, basename):
    """
    在内存中生成报告 Excel 文件，并返回它们的二进制内容和文件名。
    """
    st.write("▶️ [4/4] 正在生成报告文件...")
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    # --- 主报告 ---
    main_report_buffer = io.BytesIO()
    with pd.ExcelWriter(main_report_buffer, engine='openpyxl') as writer: # type: ignore
        fulfillment_df.to_excel(writer, sheet_name='Fulfillment_Report', index=False)
        if not unfulfillment_df.empty:
            unfulfillment_df.to_excel(writer, sheet_name='Unfulfillment_Report', index=False)
    main_report_buffer.seek(0)
    main_report_filename = f"{basename}_Report_{timestamp}.xlsx"
    st.write(f"   - 主报告 '{main_report_filename}' 已生成。")

    # --- Debug 报告 ---
    debug_report_buffer = None
    debug_filename = None
    if debug_dfs:
        debug_report_buffer = io.BytesIO()
        with pd.ExcelWriter(debug_report_buffer, engine='openpyxl') as writer: # type: ignore
            for name, df in debug_dfs.items():
                if df is not None and not df.empty:
                    df.to_excel(writer, sheet_name=f"DEBUG_{name}", index=False)
        debug_report_buffer.seek(0)
        debug_filename = f"DEBUG_{basename}_{timestamp}.xlsx"
        st.write(f"   - Debug 报告 '{debug_filename}' 已生成。")
        
    return main_report_buffer, main_report_filename, debug_report_buffer, debug_filename


# ==============================================================================
# Streamlit 网页界面布局
# ==============================================================================

# --- 页面基础设置 ---
st.set_page_config(
    page_title="库存匹配与报告自动化工具",
    page_icon="📦",
    layout="wide"
)

# --- 初始化 Session State ---
# 这是新添加的部分，用于在页面刷新时保存状态
if 'processed' not in st.session_state:
    st.session_state.processed = False
    st.session_state.main_report_bytes = None
    st.session_state.main_report_fname = ""
    st.session_state.debug_report_bytes = None
    st.session_state.debug_report_fname = ""
    st.session_state.fulfillment_preview = None

# --- 侧边栏 ---
with st.sidebar:
    st.image("https://www.streamlit.io/images/brand/streamlit-logo-secondary-colormark-darktext.png", width=250)
    st.title("📖 操作指南")
    st.info(
        """
        1.  在主界面点击 **'Browse files'** 按钮上传您的库存交易数据 Excel 文件。
        2.  文件上传后，点击 **'🚀 开始处理'** 按钮。
        3.  处理完成后，下方将出现报告下载链接。
        """
    )
    st.warning(
        """
        **注意**:
        - 请确保上传的文件是 `.xlsx` 或 `.xls` 格式。
        - 数据处理在云端进行，您的文件不会被保存。
        - 刷新页面将清空所有状态。
        """
    )

# --- 主界面 ---
st.title("📦 库存匹配与报告自动化工具")
st.markdown("##### 一个将复杂的库存交易数据，通过先进先出(FIFO)原则自动进行供需匹配的智能工具。")
st.markdown("---")

# 1. 文件上传
st.header("第 1 步: 上传您的 Excel 文件")
uploaded_file = st.file_uploader(
    "将文件拖拽至此或点击选择文件", 
    type=["xlsx", "xls"],
    label_visibility="collapsed"
)

# 2. 选项和执行按钮
if uploaded_file is not None:
    st.success(f"✅ 文件 **{uploaded_file.name}** 已成功上传。")
    st.header("第 2 步: 选择选项并开始处理")
    
    debug_mode = st.checkbox("🔍 开启 Debug 模式", help="如果勾选，将额外生成一个包含中间过程数据（如Stock, Supply, Demand表）的详细报告，用于问题排查。")
    
    if st.button("🚀 开始处理", type="primary", use_container_width=True):
        
        # 初始化
        file_name = uploaded_file.name
        file_content = uploaded_file.getvalue()
        output_basename = os.path.splitext(file_name)[0]
        
        # 创建一个容器来显示处理日志
        log_container = st.expander("显示处理日志", expanded=True)
        
        with log_container:
            try:
                # --- 执行核心流程 ---
                main_df, removed_rows_df = load_and_prepare_data(file_name, file_content)

                if main_df is not None and not main_df.empty:
                    stock_table, supply_table, demand_table = create_logic_tables(main_df)
                    fulfillment_report, unfulfillment_report = run_fifo_matching(stock_table, supply_table, demand_table)
                    
                    debug_data = {}
                    if debug_mode:
                        debug_data = {
                            "stock": stock_table,
                            "supply": supply_table,
                            "demand": demand_table,
                            "removed_rows": removed_rows_df
                        }

                    # --- 将生成的文件存入 Session State ---
                    main_bytes, main_fname, debug_bytes, debug_fname = generate_report_excel(
                        fulfillment_report, unfulfillment_report, debug_data, output_basename
                    )
                    
                    st.session_state.processed = True
                    st.session_state.main_report_bytes = main_bytes
                    st.session_state.main_report_fname = main_fname
                    st.session_state.debug_report_bytes = debug_bytes
                    st.session_state.debug_report_fname = debug_fname
                    st.session_state.fulfillment_preview = fulfillment_report
                    
                    st.success("🎉 **处理完成！请在下方下载您的报告。**")

                elif main_df is not None and main_df.empty:
                    st.error("🔴 执行流程终止，因为所有行都在数据清洗中被移除。请检查原始数据格式。")
                else:
                    st.error("🔴 执行流程因数据加载失败而终止。")

            except Exception as e:
                st.error(f"处理过程中发生未知错误: {e}")
                st.exception(e) # 打印详细的错误堆栈信息，方便调试

# --- 结果展示和下载 ---
# 这是修改后的部分：现在它会检查 Session State 来决定是否显示下载按钮
if st.session_state.processed:
    st.header("第 3 步: 下载报告")
    
    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            label="📥 下载主要报告",
            data=st.session_state.main_report_bytes,
            file_name=st.session_state.main_report_fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
    
    if st.session_state.debug_report_bytes:
         with col2:
            st.download_button(
                label="📥 下载 Debug 报告",
                data=st.session_state.debug_report_bytes,
                file_name=st.session_state.debug_report_fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
    
    # 预览满足报告的前10行
    if st.session_state.fulfillment_preview is not None and not st.session_state.fulfillment_preview.empty:
        st.markdown("---")
        st.subheader("满足报告 (Fulfillment Report) 预览")
        st.dataframe(st.session_state.fulfillment_preview.head(10))
