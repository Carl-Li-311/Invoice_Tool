"""
财务工具集 - Streamlit 多页面应用
包含：发票分拣台、银行流水格式化
"""
import os
import re
import zipfile
import xml.etree.ElementTree as ET
import streamlit as st
import pandas as pd
from io import BytesIO
from streamlit_option_menu import option_menu

st.set_page_config(page_title="财务工具集", page_icon="📊", layout="wide")

# =============================================================================
# 一、银行流水处理器 - 核心逻辑
# =============================================================================


def process_file_smartly(uploaded_file) -> pd.DataFrame | str:
    """
    智能读取并处理流水文件（纯内存，支持 UploadedFile）。
    先尝试 Excel，失败则尝试 CSV（header=9, encoding='gbk'）。
    """
    file_bytes = uploaded_file.getvalue()
    buffer = BytesIO(file_bytes)
    df = None

    try:
        df = pd.read_excel(buffer, header=9)
    except Exception as e_excel:
        buffer.seek(0)
        try:
            df = pd.read_csv(buffer, header=9, encoding='gbk', thousands=',')
        except Exception as e_csv:
            return f"无法解析文件！请确保文件格式正确且标题在第10行。\n\nExcel 读取错误: {e_excel}\n\nCSV 读取错误: {e_csv}"

    # 数据处理流程
    try:
        df.columns = df.columns.str.strip()
        df.dropna(how='all', inplace=True)

        df['借方发生额/元(支取)'] = pd.to_numeric(df['借方发生额/元(支取)'], errors='coerce').fillna(0)
        df['贷方发生额/元(收入)'] = pd.to_numeric(df['贷方发生额/元(收入)'], errors='coerce').fillna(0)
        df['交易时间'] = pd.to_datetime(df['交易时间'], errors='coerce')
        df.dropna(subset=['交易时间'], inplace=True)

        output_df = pd.DataFrame()
        output_df['账户明细编号-交易流水号'] = df['账户明细编号-交易流水号']
        output_df['差额/元(支取-收入)'] = df['借方发生额/元(支取)'] - df['贷方发生额/元(收入)']
        output_df['交易日期'] = df['交易时间'].dt.strftime('%Y-%m-%d')
        output_df['交易时刻'] = df['交易时间'].dt.strftime('%H:%M:%S')
        output_df['对方户名'] = df['对方户名']
        output_df['备注'] = df['备注']
        output_df['摘要'] = df['摘要']

        return output_df

    except KeyError as e_key:
        return f"数据处理步骤出错: 找不到指定的列！\n\n错误详情: {e_key}\n\n请检查原始文件的列名是否与代码要求的一致。\n程序找到的列名是: {df.columns.tolist()}"
    except Exception as e_process:
        return f"数据处理步骤出现未知错误: {e_process}"


def render_bank_statement_page():
    """银行流水格式化页面"""
    st.subheader("🏦 银行流水格式化")
    st.caption("上传 .xls 或 .csv 流水文件，标题需在第 10 行")

    uploaded_file = st.file_uploader(
        "选择流水文件",
        type=["xls", "xlsx", "csv"],
        help="支持 .xls、.xlsx、.csv，标题在第 10 行",
    )

    if not uploaded_file:
        st.info("👆 请上传流水文件")
        return

    if st.button("开始处理"):
        with st.spinner("处理中..."):
            result = process_file_smartly(uploaded_file)

        if isinstance(result, pd.DataFrame):
            st.success(f"处理完成，共 **{len(result)}** 条记录")

            st.dataframe(result, use_container_width=True)

            excel_buffer = BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                result.to_excel(writer, index=False, sheet_name='流水明细')
            excel_buffer.seek(0)

            base_name = uploaded_file.name.rsplit(".", 1)[0]
            st.download_button(
                "⬇️ 下载 Excel",
                data=excel_buffer.getvalue(),
                file_name=f"{base_name}_已整理.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="bank_excel_download",
            )
        else:
            st.error(result)


# =============================================================================
# 二、发票分拣台 - 核心逻辑
# =============================================================================

COLUMN_MAPPING = {
    'VIRTUAL_VoucherNumber': '凭证号',
    'TaxSupervisionInfo_IssueTime': '开票日期',
    'TaxSupervisionInfo_InvoiceNumber': '发票号',
    'EInvoiceData_BuyerInformation_BuyerName': '买方公司',
    'EInvoiceData_SellerInformation_SellerName': '卖方公司',
    'EInvoiceData_IssuItemInformation_ItemName': '内容',
    'EInvoiceData_BasicInformation_TotalAmWithoutTax': '金额',
    'EInvoiceData_BasicInformation_TotalTaxAm': '税金',
    'EInvoiceData_BasicInformation_TotalTax-includedAmount': '价税合计',
    'Header_InherentLabel_GeneralOrSpecialVAT_LabelName': '专票/普票',
    'EInvoiceData_SpecificInformation_RedEInvoice_OriginalInvoiceCode': '红冲发票',
    'EInvoiceData_AdditionalInformation_Remark': '备注'
}

EXPECTED_COLUMNS = list(COLUMN_MAPPING.values())


def _local_tag(tag):
    if tag and '}' in tag:
        return tag.split('}', 1)[1]
    return tag


def flatten_xml_element(element, parent_key='', sep='_'):
    items = {}
    for child in element:
        local_tag = _local_tag(child.tag)
        new_key = parent_key + sep + local_tag if parent_key else local_tag
        if len(child) > 0:
            items.update(flatten_xml_element(child, new_key, sep=sep))
        else:
            items[new_key] = child.text.strip() if child.text else ''
    return items


def split_content_and_category(text: str) -> tuple[str, str]:
    """
    将 *类别名称*具体商品名称 拆分为 (类别, 内容)。
    若无星号，返回 ('', 原字符串)。
    """
    if not text or not isinstance(text, str):
        return '', text or ''
    m = re.match(r'\*([^*]*)\*(.*)', text)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return '', text


def parse_xml_to_row(flat_data: dict) -> dict:
    issue_date = flat_data.get('TaxSupervisionInfo_IssueTime', '')
    invoice_num = flat_data.get('TaxSupervisionInfo_InvoiceNumber', '')
    voucher_num = f"{issue_date}-{invoice_num}" if issue_date and invoice_num else 'N/A'
    row = {}
    for xml_key, chinese_name in COLUMN_MAPPING.items():
        if xml_key == 'VIRTUAL_VoucherNumber':
            row[chinese_name] = voucher_num
        else:
            row[chinese_name] = flat_data.get(xml_key, '')

    # 拆分 内容 列：*类别*具体商品 -> 类别 + 内容
    raw_content = row.get('内容', '')
    category, content = split_content_and_category(raw_content)
    row['类别'] = category
    row['内容'] = content

    # 车牌号：仅从 Toll_PlateNumber 提取，不存在或为空则留空
    plate = str(flat_data.get('EInvoiceData_SpecificInformation_Toll_PlateNumber') or '').strip()
    row['车牌号'] = plate
    return row


def build_new_filename(issue_date: str, invoice_num: str, add_prefix: bool) -> str:
    if not issue_date or not invoice_num:
        return ""
    base = f"{issue_date.replace('-', '')}_{invoice_num}"
    if add_prefix:
        base = "A" + base
    return re.sub(r'[\\/*?:"<>|]', '', base)


def build_unified_file_pool(uploaded_files: list) -> dict[str, bytes]:
    """
    前置处理：将上传的文件（含 ZIP 内提取的）合并为统一内存文件池。
    纯内存处理，不写入本地硬盘。
    返回 {"文件名": bytes_data}
    """
    pool = {}
    for f in uploaded_files:
        name_lower = f.name.lower()
        if name_lower.endswith('.zip'):
            try:
                with zipfile.ZipFile(BytesIO(f.getvalue()), 'r') as zf:
                    for member in zf.namelist():
                        base_name = os.path.basename(member)
                        if not base_name:
                            continue
                        ext = base_name.lower().rsplit('.', 1)[-1] if '.' in base_name else ''
                        if ext in ('xml', 'pdf'):
                            pool[base_name] = zf.read(member)
            except Exception as e:
                st.warning(f"无法解析 ZIP 文件 {f.name}: {e}")
        elif name_lower.endswith(('.xml', '.pdf')):
            pool[f.name] = f.getvalue()
    return pool


def process_uploaded_invoice_files(file_pool: dict[str, bytes]) -> tuple[pd.DataFrame, dict]:
    """
    从统一文件池解析 XML，构建 DataFrame 和 file_store。
    file_pool: {"文件名": bytes_data}
    """
    xml_file_names = [n for n in file_pool if n.lower().endswith('.xml')]
    pdf_by_prefix = {}
    for name in file_pool:
        if name.lower().endswith('.pdf'):
            match = re.match(r"(dzfp_\d{20})", name)
            if match:
                pdf_by_prefix[match.group(1)] = file_pool[name]

    rows = []
    parsed_xml_names = []
    file_store = {}

    for xml_name in xml_file_names:
        xml_bytes = file_pool[xml_name]
        try:
            root = ET.fromstring(xml_bytes)
            flat_data = flatten_xml_element(root)
            row = parse_xml_to_row(flat_data)
            rows.append(row)
            parsed_xml_names.append(xml_name)

            match = re.match(r"(dzfp_\d{20})", xml_name)
            pdf_bytes = pdf_by_prefix.get(match.group(1)) if match else None

            file_store[xml_name] = {"xml_bytes": xml_bytes, "pdf_bytes": pdf_bytes}
        except Exception as e:
            st.warning(f"解析 {xml_name} 失败: {e}")

    if not rows:
        return pd.DataFrame(), {}

    df = pd.DataFrame(rows)
    # 列顺序：在 内容 前插入 类别，在 内容 后插入 车牌号
    cols = []
    for c in EXPECTED_COLUMNS:
        if c == "内容":
            cols.append("类别")
        cols.append(c)
        if c == "内容":
            cols.append("车牌号")
    df = df[cols]
    df.insert(0, "原始文件名", parsed_xml_names)
    df.insert(0, "所属分类", "未分类")

    return df, file_store


def generate_zip(
    df: pd.DataFrame,
    file_store: dict,
    file_pool: dict,
    rename_files: bool,
    add_prefix: bool,
) -> bytes:
    """
    按分类生成 ZIP 压缩包。
    rename_files=False: 使用原始文件名写入
    rename_files=True: 按开票日期_发票号重命名，add_prefix=True 时加 'A' 前缀
    """
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
        for cat in df["所属分类"].unique().tolist():
            safe_name = re.sub(r'[\\/*?:"<>|]', '_', str(cat))
            cat_folder = f"{safe_name}/"

            sub_df = df[df["所属分类"] == cat].copy()
            sub_df_export = sub_df.drop(columns=["所属分类"], errors="ignore")

            # 追加汇总行：第一列填"合计"，价税合计列求和，其余列留空
            total_col = "价税合计"
            sum_value = pd.to_numeric(sub_df_export[total_col], errors="coerce").fillna(0).sum() if total_col in sub_df_export.columns else 0
            summary_row = {c: "" for c in sub_df_export.columns}
            summary_row[sub_df_export.columns[0]] = "合计"
            if total_col in sub_df_export.columns:
                summary_row[total_col] = float(sum_value)
            sub_df_with_total = pd.concat([sub_df_export, pd.DataFrame([summary_row])], ignore_index=True)

            excel_buffer = BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                sub_df_with_total.to_excel(writer, index=False, sheet_name='发票明细')
            excel_buffer.seek(0)
            zf.writestr(f"{cat_folder}发票明细.xlsx", excel_buffer.getvalue())

            for _, row in sub_df.iterrows():
                orig_name = row["原始文件名"]
                if orig_name not in file_store:
                    continue
                store = file_store[orig_name]
                pdf_base = orig_name.rsplit(".", 1)[0] + ".pdf"
                if rename_files:
                    issue_date = str(row.get("开票日期", ""))
                    invoice_num = str(row.get("发票号", ""))
                    new_base = build_new_filename(issue_date, invoice_num, add_prefix)
                    if not new_base:
                        new_base = orig_name.rsplit(".", 1)[0]
                    xml_name = f"{new_base}.xml"
                    pdf_name = f"{new_base}.pdf"
                else:
                    xml_name = orig_name
                    pdf_name = pdf_base

                zf.writestr(f"{cat_folder}{xml_name}", store["xml_bytes"])
                pdf_bytes = store.get("pdf_bytes")
                if not pdf_bytes and pdf_base in file_pool:
                    pdf_bytes = file_pool[pdf_base]
                if pdf_bytes:
                    zf.writestr(f"{cat_folder}{pdf_name}", pdf_bytes)

    zip_buffer.seek(0)
    return zip_buffer.getvalue()


def render_invoice_page():
    """发票分拣台页面"""
    st.subheader("🧾 发票分拣台")
    st.caption("上传 XML/PDF，打标签分类，打包下载")

    if "invoice_df" not in st.session_state:
        st.session_state.invoice_df = pd.DataFrame()
    if "file_store" not in st.session_state:
        st.session_state.file_store = {}
    if "file_pool" not in st.session_state:
        st.session_state.file_pool = {}
    if "table_key" not in st.session_state:
        st.session_state.table_key = 0
    if "uploader_key" not in st.session_state:
        st.session_state.uploader_key = 0

    uploaded_files = st.file_uploader(
        "选择 XML、PDF 或 ZIP 文件（可多选）",
        type=["xml", "pdf", "zip"],
        accept_multiple_files=True,
        help="支持 .xml、.pdf、.zip（ZIP 内 XML/PDF 自动提取），PDF 通过 dzfp_ 前缀与 XML 匹配",
        key=f"invoice_uploader_{st.session_state.uploader_key}",
    )

    if st.button("🗑️ 一键清空上传及数据"):
        st.session_state.uploader_key += 1
        st.session_state.invoice_df = pd.DataFrame()
        st.session_state.file_store = {}
        st.session_state.file_pool = {}
        st.session_state.table_key = 0
        st.rerun()

    if uploaded_files:
        file_pool = build_unified_file_pool(uploaded_files)
        xml_count = sum(1 for n in file_pool if n.lower().endswith('.xml'))
        if xml_count > 0 and (not st.session_state.invoice_df.shape[0] or st.button("🔄 重新解析", key="reparse")):
            df, store = process_uploaded_invoice_files(file_pool)
            if not df.empty:
                st.session_state.invoice_df = df
                st.session_state.file_store = store
                st.session_state.file_pool = file_pool
                st.success(f"已解析 {len(df)} 个 XML 发票")
                st.rerun()

    df = st.session_state.invoice_df
    file_store = st.session_state.file_store
    file_pool = st.session_state.file_pool

    if df.empty:
        st.info("👆 请上传 XML、PDF 或 ZIP 文件（ZIP 内 XML/PDF 自动提取）")
        return

    event = st.dataframe(
        df,
        key=f"invoice_table_{st.session_state.table_key}",
        use_container_width=True,
        height=600,
        on_select="rerun",
        selection_mode="multi-row",
        column_config={
            "原始文件名": None,
            "凭证号": None,
        },
        hide_index=True,
    )

    st.markdown("**快捷打标**")
    col1, col2, col3, col4, col5, col6, col7, col8 = st.columns([1, 1, 1, 1, 1, 1, 2, 1])
    quick_tags = ["办公", "差旅", "招待", "福利", "停车", "交通"]
    tag_cols = [col1, col2, col3, col4, col5, col6]
    table_state = st.session_state.get(f"invoice_table_{st.session_state.table_key}")
    selected_rows = (getattr(getattr(table_state, "selection", None), "rows", None) or []) if table_state else []

    for i, tag in enumerate(quick_tags):
        with tag_cols[i]:
            if st.button(tag, key=f"tag_{tag}", use_container_width=True):
                if selected_rows:
                    updated_df = st.session_state.invoice_df.copy()
                    updated_df.iloc[selected_rows, updated_df.columns.get_loc("所属分类")] = tag
                    st.session_state.invoice_df = updated_df
                    st.session_state.table_key += 1
                    st.success(f"已将 {len(selected_rows)} 条记录标记为「{tag}」")
                    st.rerun()
                else:
                    st.warning("请先在表格中选中要分类的行")

    with col7:
        custom_tag = st.text_input("自定义标签", placeholder="输入分类名称", label_visibility="collapsed", key="custom_tag")
    with col8:
        apply_custom = st.button("应用自定义", key="apply_custom", use_container_width=True)

    if apply_custom and custom_tag.strip():
        if selected_rows:
            updated_df = st.session_state.invoice_df.copy()
            updated_df.iloc[selected_rows, updated_df.columns.get_loc("所属分类")] = custom_tag.strip()
            st.session_state.invoice_df = updated_df
            st.session_state.table_key += 1
            st.success(f"已将 {len(selected_rows)} 条记录标记为「{custom_tag.strip()}」")
            st.rerun()
        else:
            st.warning("请先在表格中选中要分类的行")

    st.markdown("**统计**")
    total = len(df)
    unclassified = (df["所属分类"] == "未分类").sum()
    amount_col, tax_col, total_col = "金额", "税金", "价税合计"
    df_for_metrics = df.copy()
    for c in [amount_col, tax_col, total_col]:
        if c in df_for_metrics.columns:
            df_for_metrics[c] = pd.to_numeric(df_for_metrics[c], errors="coerce").fillna(0)

    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        st.metric("发票总数", total)
    with c2:
        st.metric("未分类", unclassified)
    with c3:
        st.metric("金额合计", f"{df_for_metrics[amount_col].sum():,.2f}" if amount_col in df_for_metrics.columns else "-")
    with c4:
        st.metric("税金合计", f"{df_for_metrics[tax_col].sum():,.2f}" if tax_col in df_for_metrics.columns else "-")
    with c5:
        st.metric("价税合计", f"{df_for_metrics[total_col].sum():,.2f}" if total_col in df_for_metrics.columns else "-")

    st.markdown("**打包下载**")
    dl_col1, dl_col2 = st.columns(2)
    with dl_col1:
        add_prefix = st.checkbox('销售发票(前缀"A")', value=False, help="勾选后，重命名的文件名前将加上A", key="add_prefix")
        zip_with_rename = generate_zip(df, file_store, file_pool, rename_files=True, add_prefix=add_prefix)
        st.download_button(
            "📥 改名并分类下载",
            data=zip_with_rename,
            file_name="invoices_by_category.zip",
            mime="application/zip",
            key="zip_with_rename",
            use_container_width=True,
        )
    with dl_col2:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        zip_no_rename = generate_zip(df, file_store, file_pool, rename_files=False, add_prefix=False)
        st.download_button(
            "📥 仅分类下载 (不改名)",
            data=zip_no_rename,
            file_name="invoices_by_category.zip",
            mime="application/zip",
            key="zip_no_rename",
            use_container_width=True,
        )


# =============================================================================
# 三、主入口 - 登录验证与侧边栏导航
# =============================================================================

if not st.session_state.get("logged_in"):
    # 未登录：仅显示密码输入和登录按钮
    st.markdown("<br><br>", unsafe_allow_html=True)
    col_left, col_center, col_right = st.columns([1, 1, 1])
    with col_center:
        pwd = st.text_input("密码", type="password", key="login_pwd", label_visibility="collapsed", placeholder="请输入密码")
        if st.button("登录", key="login_btn"):
            try:
                if pwd == st.secrets["password"]:
                    st.session_state.logged_in = True
                    st.rerun()
                else:
                    st.error("密码错误，请重试")
            except Exception as e:
                st.error(f"验证失败：{e}")
    st.stop()

# 已登录：渲染导航和业务模块
st.title("📊 财务工具集")

with st.sidebar:
    page = option_menu(
        menu_title=None,
        options=["发票分拣台", "银行流水格式化"],
        icons=["receipt", "bank"],
        default_index=0,
        styles={
            "nav-link-selected": {"background-color": "#3bb29c"},
            "container": {"padding": "0"},
            "icon": {"font-size": "1.1rem"},
        },
    )

if page == "发票分拣台":
    render_invoice_page()
else:
    render_bank_statement_page()
