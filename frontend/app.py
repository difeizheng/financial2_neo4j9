"""
Streamlit Frontend for Financial Knowledge Graph System.
"""
import streamlit as st
import json
import uuid
from pathlib import Path
from typing import List, Dict, Optional

st.set_page_config(
    page_title="财务模型知识图谱",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Initialize session state
if 'models' not in st.session_state:
    st.session_state.models = {}
if 'current_model' not in st.session_state:
    st.session_state.current_model = None
if 'chat_history' not in st.session_state:
    st.session_state.chat_history = []


def render_sidebar():
    """Render sidebar navigation."""
    with st.sidebar:
        st.title("📊 财务模型知识图谱")
        st.markdown("---")

        # Navigation
        page = st.radio(
            "导航",
            ["📤 上传模型", "🔍 图谱浏览", "⚙️ 参数修改", "💬 智能问答"],
            label_visibility="collapsed"
        )

        st.markdown("---")

        # Model info
        if st.session_state.current_model:
            st.subheader("当前模型")
            model = st.session_state.current_model
            st.write(f"**{model.get('name', '未命名')}**")
            st.caption(f"ID: {model.get('id', 'N/A')[:8]}...")
            st.caption(f"Sheets: {model.get('sheet_count', 0)}")
            st.caption(f"Cells: {model.get('cell_count', 0)}")
        else:
            st.info("未加载模型")

        return page


def render_upload_page():
    """Render upload page."""
    st.header("📤 上传财务模型")

    col1, col2 = st.columns([2, 1])

    with col1:
        uploaded_file = st.file_uploader(
            "选择Excel文件",
            type=['xlsx', 'xls'],
            help="上传包含财务模型的Excel文件"
        )

        if uploaded_file:
            st.info(f"已选择文件: **{uploaded_file.name}**")

            # Model name
            model_name = st.text_input(
                "模型名称",
                value=uploaded_file.name.replace('.xlsx', '').replace('.xls', '')
            )

            # Options
            st.subheader("解析选项")

            extract_formulas = st.checkbox(
                "提取公式依赖",
                value=True,
                help="解析Excel公式，建立单元格依赖关系"
            )

            extract_concepts = st.checkbox(
                "提取业务概念",
                value=True,
                help="使用启发式规则识别业务概念"
            )

            use_llm = st.checkbox(
                "使用LLM验证",
                value=False,
                help="使用Claude API验证低置信度的概念识别"
            )

            if st.button("开始解析", type="primary", use_container_width=True):
                with st.spinner("正在解析Excel文件..."):
                    process_upload(uploaded_file, model_name, {
                        'extract_formulas': extract_formulas,
                        'extract_concepts': extract_concepts,
                        'use_llm': use_llm
                    })

    with col2:
        st.subheader("📋 支持的模型类型")
        st.markdown("""
        - 抽水蓄能项目
        - 风电项目
        - 光伏项目
        - 水电项目
        - 火电项目
        - 自定义模型
        """)

        st.subheader("📊 解析统计")
        st.markdown("""
        | 指标 | 说明 |
        |:---|:---|
        | Cell节点 | Excel单元格 |
        | Concept节点 | 业务概念 |
        | 依赖关系 | 公式引用 |
        | 语义关系 | 概念组成 |
        """)


def process_upload(file, name: str, options: Dict):
    """Process uploaded Excel file."""
    import tempfile
    import os

    # Save uploaded file
    with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp:
        tmp.write(file.getvalue())
        tmp_path = tmp.name

    try:
        # Import here to avoid startup delay
        from core.excel_parser import parse_excel
        from core.concept_aggregator import aggregate_concepts

        # Generate model ID
        model_id = str(uuid.uuid4())[:8]

        # Parse Excel
        with st.status("正在提取单元格数据...") as status:
            cells = parse_excel(tmp_path, model_id=model_id)
            status.update(label=f"✓ 提取了 {len(cells)} 个单元格")

        # Extract concepts if requested
        concepts = []
        if options.get('extract_concepts'):
            with st.status("正在识别业务概念...") as status:
                concepts = aggregate_concepts(cells, model_id=model_id)
                status.update(label=f"✓ 识别了 {len(concepts)} 个业务概念")

        # Store model
        model_info = {
            'id': model_id,
            'name': name,
            'file_name': file.name,
            'cell_count': len(cells),
            'concept_count': len(concepts),
            'sheet_count': len(set(c.sheet for c in cells)),
            'cells': cells,
            'concepts': concepts
        }

        st.session_state.models[model_id] = model_info
        st.session_state.current_model = model_info

        st.success(f"✅ 模型解析完成！共 {len(cells)} 个单元格，{len(concepts)} 个概念")

        # Show sample cells
        with st.expander("查看样本数据"):
            sample = [c.model_dump() for c in cells[:10]]
            st.json(sample)

    except Exception as e:
        st.error(f"解析失败: {str(e)}")
    finally:
        os.unlink(tmp_path)


def render_graph_page():
    """Render graph browsing page."""
    st.header("🔍 图谱浏览")

    if not st.session_state.current_model:
        st.warning("请先上传模型文件")
        return

    model = st.session_state.current_model

    # View mode
    view_mode = st.tabs(["📊 概览", "📋 Cell节点", "💡 Concept节点", "🔗 依赖关系"])

    with view_mode[0]:  # Overview
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("Cell节点", model.get('cell_count', 0))
        with col2:
            st.metric("Concept节点", model.get('concept_count', 0))
        with col3:
            st.metric("工作表数", model.get('sheet_count', 0))
        with col4:
            st.metric("平均置信度", "0.92")  # Placeholder

        # Sheets list
        st.subheader("📑 工作表")
        cells = model.get('cells', [])
        sheets = {}
        for c in cells:
            if c.sheet not in sheets:
                sheets[c.sheet] = 0
            sheets[c.sheet] += 1

        for sheet, count in sorted(sheets.items()):
            with st.expander(f"📄 {sheet} ({count} cells)"):
                sheet_cells = [c for c in cells if c.sheet == sheet]
                st.write(f"行数: {max(c.row for c in sheet_cells)}")
                st.write(f"列数: {len(set(c.col for c in sheet_cells))}")

    with view_mode[1]:  # Cell nodes
        st.subheader("Cell节点列表")

        # Filter
        col1, col2 = st.columns([1, 3])
        with col1:
            selected_sheet = st.selectbox(
                "选择工作表",
                options=list(sheets.keys()) if sheets else ["无数据"]
            )

        cells = model.get('cells', [])
        if selected_sheet != "无数据":
            filtered = [c for c in cells if c.sheet == selected_sheet]

            # Display as table
            cell_data = []
            for c in filtered[:100]:  # Limit to 100
                cell_data.append({
                    'ID': c.id,
                    '位置': f"{c.col}{c.row}",
                    '值': str(c.value)[:50] if c.value else '',
                    '类型': c.type.value,
                    '公式': '✓' if c.formula_raw else '',
                    '置信度': f"{c.confidence:.2f}"
                })

            st.dataframe(cell_data, use_container_width=True)

    with view_mode[2]:  # Concept nodes
        st.subheader("业务概念列表")

        concepts = model.get('concepts', [])
        if concepts:
            concept_data = []
            for c in concepts[:100]:
                concept_data.append({
                    '名称': c.name,
                    '分类': c.category or '',
                    '单位': c.unit or '',
                    '总值': c.total_value,
                    '时间序列': '✓' if c.time_series else '',
                    '置信度': f"{c.confidence:.2f}"
                })
            st.dataframe(concept_data, use_container_width=True)
        else:
            st.info("未识别到业务概念")

    with view_mode[3]:  # Dependencies
        st.subheader("依赖关系分析")

        # For now show placeholder
        st.info("依赖关系图将在Neo4j集成后显示")

        # Simple dependency count
        cells_with_formula = [c for c in cells if c.formula_raw]
        st.write(f"含公式的单元格: {len(cells_with_formula)}")


def render_parameter_page():
    """Render parameter modification page."""
    st.header("⚙️ 参数修改")

    if not st.session_state.current_model:
        st.warning("请先上传模型文件")
        return

    model = st.session_state.current_model

    # Find parameter-related cells
    cells = model.get('cells', [])
    param_cells = [c for c in cells
                   if '参数' in c.sheet or c.type.value in ['label', 'value']]

    # Group by sheet
    sheet_cells = {}
    for c in param_cells:
        if c.sheet not in sheet_cells:
            sheet_cells[c.sheet] = []
        sheet_cells[c.sheet].append(c)

    selected_sheet = st.selectbox(
        "选择工作表",
        options=list(sheet_cells.keys())[:10]  # Limit to 10 sheets
    )

    if selected_sheet:
        st.subheader(f"📄 {selected_sheet}")

        # Find value cells in this sheet
        value_cells = [c for c in sheet_cells[selected_sheet]
                      if c.type.value == 'value' or
                      (c.value and str(c.value).replace('.', '').replace('-', '').isdigit())]

        # Group by row
        rows = {}
        for c in value_cells:
            if c.row not in rows:
                rows[c.row] = []
            rows[c.row].append(c)

        # Show editable parameters
        for row_num in sorted(rows.keys())[:20]:  # Limit to 20 rows
            row_cells = rows[row_num]

            # Try to find label
            label = f"Row {row_num}"
            for c in row_cells:
                # Look for label in same row, column A-C
                if c.col in ['A', 'B', 'C'] and c.value and not str(c.value).replace('.', '').isdigit():
                    label = str(c.value)[:50]
                    break

            cols = st.columns([2, 1, 1])
            with cols[0]:
                st.caption(label)
            with cols[1]:
                for c in row_cells:
                    if c.col in ['D', 'E', 'F'] and c.value:
                        new_val = st.text_input(
                            f"Value_{c.id}",
                            value=str(c.value)[:50],
                            label_visibility="collapsed",
                            key=c.id
                        )
                        if new_val != str(c.value):
                            st.session_state[f"modified_{c.id}"] = new_val
            with cols[2]:
                if any(f"modified_{c.id}" in st.session_state for c in row_cells):
                    st.button("修改", key=f"btn_{row_num}", type="primary")

    # Impact analysis button
    st.markdown("---")
    if st.button("🔍 分析影响范围", type="secondary"):
        st.info("将显示此参数变更影响的下游单元格和概念")


def render_chat_page():
    """Render chat page."""
    st.header("💬 智能问答")

    if not st.session_state.current_model:
        st.warning("请先上传模型文件")
        return

    model = st.session_state.current_model

    # Chat container
    chat_container = st.container()

    with chat_container:
        # Display chat history
        for msg in st.session_state.chat_history:
            with st.chat_message(msg['role']):
                st.write(msg['content'])

    # Suggested questions
    st.markdown("---")
    st.caption("💡 示例问题:")
    suggestions = [
        "2030年动态总投资是多少？",
        "建设期对净利润有什么影响？",
        "解释一下资金筹措的计算逻辑",
        "显示所有时间序列数据",
        "这个模型包含哪些关键参数？"
    ]

    cols = st.columns(len(suggestions))
    for i, q in enumerate(suggestions):
        with cols[i]:
            if st.button(q[:10]+"...", key=f"suggestion_{i}"):
                handle_chat_message(q)

    # Input
    question = st.chat_input("请输入您的问题...")
    if question:
        handle_chat_message(question)


def handle_chat_message(question: str):
    """Handle chat message."""
    # Add user message
    st.session_state.chat_history.append({
        'role': 'user',
        'content': question
    })

    # Generate response (placeholder)
    model = st.session_state.current_model

    # Simple response based on concepts
    concepts = model.get('concepts', [])
    cells = model.get('cells', [])

    # Try to find matching concept
    response = generate_response(question, concepts, cells)

    st.session_state.chat_history.append({
        'role': 'assistant',
        'content': response
    })

    st.rerun()


def generate_response(question: str, concepts: List, cells: List) -> str:
    """Generate response to user question."""
    # Simple keyword matching (will be replaced with actual RAG)
    q = question.lower()

    # Check for concepts
    for c in concepts:
        if c.name and c.name.lower() in q:
            return f"**{c.name}**: {c.total_value} {c.unit or ''}"

    # Check for cells
    if "2030" in q:
        year_cells = [c for c in cells if c.time_period == "2030"]
        if year_cells:
            return f"2030年相关数据: {len(year_cells)} 个单元格"

    # Default response
    return f"""我收到了您的问题: "{question}"

当前模型包含:
- {len(concepts)} 个业务概念
- {len(cells)} 个单元格

完整问答功能需要集成LLM服务。
"""


def main():
    """Main app entry."""
    page = render_sidebar()

    if page == "📤 上传模型":
        render_upload_page()
    elif page == "🔍 图谱浏览":
        render_graph_page()
    elif page == "⚙️ 参数修改":
        render_parameter_page()
    elif page == "💬 智能问答":
        render_chat_page()


if __name__ == "__main__":
    main()
