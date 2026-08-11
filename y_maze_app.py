import streamlit as st
import pandas as pd
import re
import openpyxl
from io import BytesIO

st.set_page_config(page_title="Y迷宫交替行为分析", page_icon="🧠", layout="wide")

# ── CSS ──
st.markdown("""
<style>
.step-box { display:flex; gap:8px; margin-bottom:20px; }
.step { flex:1; padding:10px 0; text-align:center; border-radius:8px; font-size:14px; font-weight:600; background:#e0e0e0; color:#757575; }
.step.active { background:#0f3460; color:#fff; }
.step.done { background:#2e7d32; color:#fff; }
.card { background:#f8f9fb; border-radius:10px; padding:20px; margin-bottom:16px; border:1px solid #e8eaed; }
.metric-box { background:#fff; border-radius:8px; padding:10px 16px; border:1px solid #e0e0e0; }
.title-red { color:#d32f2f; }
.title-blue { color:#1565c0; }
</style>
""", unsafe_allow_html=True)

def alternating_title(text):
    chars = []
    colors = ['title-red', 'title-blue']
    for i, ch in enumerate(text):
        chars.append(f'<span class="{colors[i % 2]}">{ch}</span>')
    return ''.join(chars)

st.markdown(f'<h1 style="text-align:center;font-size:28px;margin-bottom:8px;">{alternating_title("圣研生物：Y迷宫数据处理平台")}</h1>', unsafe_allow_html=True)

# ── Helpers ──
def clean_entry(entry):
    if entry is None or (isinstance(entry, float) and pd.isna(entry)):
        return None
    s = str(entry)
    if '头部探究区域' in s:
        return None
    if s in {"进入区域:''", "进入区域:'中央'", "进入区域:'中心'"}:
        return None
    m = re.search(r"进入区域:'臂([ABC])'", s)
    if m:
        return f"进入区域:'{m.group(1)}臂'"
    return s

def get_arm_letter(entry):
    m = re.search(r"进入区域:'([ABC])臂'", entry)
    return m.group(1) if m else None

def calc_alternation(col):
    n = len(col)
    total = n - 2 if n >= 3 else 0
    eff = 0
    for i in range(n - 2):
        a, b, c = col[i], col[i+1], col[i+2]
        if a != b and b != c and a != c:
            eff += 1
    rate = round(eff / total * 100, 2) if total > 0 else 0.0
    return eff, total, rate

# ── State ──
if 'step' not in st.session_state:
    st.session_state.step = 1
if 'cleaned' not in st.session_state:
    st.session_state.cleaned = None
if 'headers' not in st.session_state:
    st.session_state.headers = None
if 'results' not in st.session_state:
    st.session_state.results = None
if 'filename' not in st.session_state:
    st.session_state.filename = None

# ── Step Indicator ──
s = st.session_state.step
steps_html = '<div class="step-box">'
for i, label in enumerate(["上传数据", "清洗 & 确认", "计算结果"], 1):
    cls = "active" if i == s else ("done" if i < s else "")
    steps_html += f'<div class="step {cls}">{i}. {label}</div>'
steps_html += '</div>'
st.markdown(steps_html, unsafe_allow_html=True)

# ──────────────── STEP 1: UPLOAD ────────────────
if st.session_state.step == 1:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown("### 📤 上传 Excel 文件")
    uploaded = st.file_uploader("选择 Y 迷宫实验数据文件（.xlsx）", type=["xlsx", "xls"])
    if uploaded:
        st.session_state.filename = uploaded.name
        wb = openpyxl.load_workbook(uploaded, data_only=True)
        ws = wb.active
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        st.session_state.headers = headers
        raw = {}
        for c, name in enumerate(headers):
            col = []
            for r in range(2, ws.max_row + 1):
                v = ws.cell(r, c + 1).value
                if v is not None:
                    col.append(v)
            raw[name] = col

        # clean immediately
        cleaned = {}
        for name in headers:
            cleaned[name] = [clean_entry(v) for v in raw[name] if clean_entry(v)]

        st.session_state.cleaned = cleaned
        max_len = max(len(col) for col in cleaned.values())
        st.success(f"✅ 文件解析成功：{len(headers)} 个样本，最大 {max_len} 行记录")

        df_preview = pd.DataFrame(dict([(k, pd.Series(v)) for k, v in cleaned.items()]))
        st.caption("清洗后数据预览（仅展示前 20 行）")
        st.dataframe(df_preview.head(20), use_container_width=True, height=300)

        col1, col2, col3 = st.columns([1, 1, 4])
        with col1:
            if st.button("🚀 确认并计算", type="primary", use_container_width=True):
                st.session_state.step = 3
                st.rerun()
        with col2:
            if st.button("👁 查看完整清洗数据", use_container_width=True):
                st.session_state.step = 2
                st.rerun()
    st.markdown('</div>', unsafe_allow_html=True)

# ──────────────── STEP 2: CLEAN PREVIEW ────────────────
elif st.session_state.step == 2:
    if st.session_state.cleaned is None:
        st.warning("请先上传文件")
        st.session_state.step = 1
        st.rerun()

    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown("### 🧹 清洗后数据（完整预览）")
    cleaned = st.session_state.cleaned
    headers = st.session_state.headers

    # stats
    cols = st.columns(len(headers))
    for i, name in enumerate(headers):
        cols[i].metric(name, len(cleaned[name]))

    df_full = pd.DataFrame(dict([(k, pd.Series(v)) for k, v in cleaned.items()]))
    st.dataframe(df_full, use_container_width=True, height=480)

    if st.button("✅ 确认清洗正确，开始计算", type="primary"):
        st.session_state.step = 3
        st.rerun()
    st.markdown('</div>', unsafe_allow_html=True)

# ──────────────── STEP 3: RESULTS ────────────────
elif st.session_state.step == 3:
    if st.session_state.cleaned is None:
        st.warning("请先上传文件")
        st.session_state.step = 1
        st.rerun()

    cleaned = st.session_state.cleaned
    headers = st.session_state.headers

    # calculate
    results = []
    control_rates, exp_rates = [], []
    for name in headers:
        entries = cleaned[name]
        eff, total, rate = calc_alternation(entries)
        results.append({"样本": name, "总进入次数": len(entries), "有效交替": eff, "总三元组数": total, "交替率(%)": rate})
        if '对照组' in name:
            control_rates.append(rate)
        else:
            exp_rates.append(rate)

    avg_ctrl = round(sum(control_rates) / len(control_rates), 2) if control_rates else 0
    avg_exp = round(sum(exp_rates) / len(exp_rates), 2) if exp_rates else 0
    df_result = pd.DataFrame(results)

    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown("### 📊 交替率计算结果")

    mcols = st.columns(4)
    mcols[0].metric("对照组平均交替率", f"{avg_ctrl}%")
    mcols[1].metric("实验组平均交替率", f"{avg_exp}%")
    mcols[2].metric("总样本数", f"{len(results)}")
    mcols[3].metric("文件", st.session_state.filename or "-")

    st.dataframe(df_result, use_container_width=True, hide_index=True, height=480)
    st.markdown('</div>', unsafe_allow_html=True)

    # download
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_result.to_excel(writer, sheet_name='交替率结果', index=False)
        df_full = pd.DataFrame(dict([(k, pd.Series(v)) for k, v in cleaned.items()]))
        df_full.to_excel(writer, sheet_name='清洗后数据', index=False)
    output.seek(0)

    col_a, col_b, col_c = st.columns([1, 1, 4])
    with col_a:
        st.download_button("⬇ 下载结果 Excel", data=output,
                           file_name="交替率结果.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary")
    with col_b:
        if st.button("🔄 重新分析"):
            st.session_state.step = 1
            st.session_state.cleaned = None
            st.session_state.headers = None
            st.session_state.results = None
            st.rerun()
