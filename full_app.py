import streamlit as st
from openai import OpenAI
import time
import io
import re
from PIL import Image
import numpy as np
from docx import Document
from openpyxl import Workbook

# ========== 火山方舟配置（云端部署专用，从st.secrets读取） ==========
ARK_API_KEY = st.secrets["ARK_API_KEY"]
MODEL_ID = st.secrets["MODEL_ID"]
BASE_URL = st.secrets["BASE_URL"]
# =====================================================================================

st.set_page_config(page_title="启发式AI学习助手", layout="wide")

st.markdown("""
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0">
""", unsafe_allow_html=True)

# ===================== 全局初始化 =====================
def global_init():
    if "cfg" not in st.session_state:
        st.session_state.cfg = {
            "grade": "高一",
            "subject": "数学",
            "intensity": "标准",
            "curriculum": "国际课程",
            "cool_until": 0,
            "思辨追问开关": True
        }
    if "bg_mode" not in st.session_state:
        st.session_state.bg_mode = "纯色"
    if "bg_color" not in st.session_state:
        st.session_state.bg_color = "#f7f8fa"
    if "bg_image" not in st.session_state:
        st.session_state.bg_image = None
    if "active_tab" not in st.session_state:
        st.session_state.active_tab = "q"
    if "q_session" not in st.session_state:
        st.session_state.q_session = {
            "question": "",
            "student_answer": "",
            "history": [],
            "level": 0,
            "last_ai": "",
            "ask_answer_cnt": 0,
            "level_history": [],
            "replay_text": "",
            "replay_note_id": None
        }
    if "k_session" not in st.session_state:
        st.session_state.k_session = {
            "input_text": "",
            "mode": "提纲生成",
            "ai_result": "",
            "last_source": ""
        }
    if "note_store" not in st.session_state:
        st.session_state.note_store = []
    if "event_log" not in st.session_state:
        st.session_state.event_log = []

global_init()
cfg = st.session_state.cfg
client = OpenAI(api_key=ARK_API_KEY, base_url=BASE_URL)

# ===================== 颜色计算 =====================
def hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))

def rgb_to_hex(r, g, b):
    r = max(0, min(255, r))
    g = max(0, min(255, g))
    b = max(0, min(255, b))
    return f"#{r:02X}{g:02X}{b:02X}"

def adjust_lightness(r, g, b, delta):
    r = max(0, min(255, r + delta))
    g = max(0, min(255, g + delta))
    b = max(0, min(255, b + delta))
    return f"#{r:02X}{g:02X}{b:02X}"

def is_light(r, g, b):
    lum = 0.299 * r + 0.587 * g + 0.114 * b
    return lum > 150

def get_image_avg_color(pil_img):
    img = pil_img.resize((100, 100))
    arr = np.array(img)
    return int(np.mean(arr[:, :, 0]),), int(np.mean(arr[:, :, 1])), int(np.mean(arr[:, :, 2]))

def apply_theme(bg_r, bg_g, bg_b, img_b64=None):
    light_mode = is_light(bg_r, bg_g, bg_b)
    bg_hex = rgb_to_hex(bg_r, bg_g, bg_b)
    fg_main = "#222831" if light_mode else "#f2f2f2"
    fg_muted = "#6c757d"
    icon_color = "#ffffff" if not light_mode else "#222831"
    border_color = adjust_lightness(bg_r, bg_g, bg_b, -18)
    sidebar_bg = adjust_lightness(bg_r, bg_g, bg_b, 6) if light_mode else adjust_lightness(bg_r, bg_g, bg_b, -6)
    card_bg = adjust_lightness(bg_r, bg_g, bg_b, 8) if light_mode else adjust_lightness(bg_r, bg_g, bg_b, -4)
    primary_btn = adjust_lightness(bg_r, bg_g, bg_b, -35)
    warning_bg = "#fff7e6"
    warning_text = "#d46b08"

    bg_css = f"background-color: {bg_hex} !important;"
    if img_b64:
        bg_css = f"""
        background-image: url("data:image/png;base64,{img_b64}");
        background-size: cover;
        background-position: center;
        background-repeat: no-repeat;
        background-attachment: fixed;
        """

    st.markdown(f"""
    <style>
    * {{
        box-sizing: border-box;
    }}
    .stApp {{
        {bg_css}
    }}
    [data-testid="stSidebar"], [data-testid="stSidebarContent"] {{
        background-color: {sidebar_bg} !important;
    }}
    .stApp [data-testid="stMarkdownContainer"],
    .stApp p, .stApp li, .stApp h1, .stApp h2, .stApp h3, .stApp h4,
    .stApp span {{
        color: {fg_main};
    }}
    .muted-text {{
        color: {fg_muted};
        font-size: 0.9rem;
    }}
    .card-wrap {{
        background-color: {card_bg};
        border-radius: 10px;
        padding: 24px;
        box-shadow: 0 2px 10px rgba(0,0,0,0.06);
        margin-bottom: 18px;
    }}
    .warning-box {{
        background-color: {warning_bg};
        color: {warning_text};
        border-radius: 8px;
        padding: 10px 14px;
        font-size: 0.88rem;
        margin-bottom:16px;
    }}

    textarea, input, select,
    [data-testid="stTextArea"] textarea,
    [data-testid="stTextInput"] input,
    [data-testid="stSelectbox"] select {{
        background-color: {card_bg} !important;
        color: {fg_main} !important;
        border: 1px solid {border_color} !important;
        border-radius: 10px !important;
        box-shadow: none !important;
    }}
    [data-testid="stTextArea"] > div,
    [data-testid="stTextInput"] > div,
    [data-testid="stSelectbox"] > div {{
        background-color: {card_bg} !important;
        box-shadow: none !important;
    }}
    ::placeholder {{
        color: #adb5bd !important;
    }}

    button {{
        border-radius: 10px !important;
        transition: all 0.18s ease;
    }}
    button[kind="primary"] {{
        background-color: {primary_btn} !important;
        color: #fff !important;
        border: none !important;
    }}
    button[kind="primary"]:hover {{
        filter: brightness(0.92);
    }}
    button[kind="secondary"] {{
        background-color: {card_bg} !important;
        color: {fg_main} !important;
        border: 1px solid {border_color} !important;
    }}
    button[kind="secondary"]:hover {{
        background-color: {adjust_lightness(bg_r,bg_g,bg_b,-8)} !important;
    }}

    hr, [data-testid="stDivider"] {{
        border-color: {border_color};
    }}
    .stRadio > div, .stCheckbox > div {{
        background-color: {card_bg} !important;
        padding: 8px 12px;
        border-radius: 10px;
    }}
    [data-testid="baseButton-header"] svg,
    [data-testid="stActionButtonIcon"] svg,
    header svg {{
        fill: {icon_color} !important;
        stroke: {icon_color} !important;
    }}
    .color-swatch > button {{
        width: 100%;
        aspect-ratio: 1 / 1;
        padding: 0;
        border-radius: 8px;
        border: none;
    }}
    </style>
    """, unsafe_allow_html=True)

# ===================== 工具函数 =====================
def add_event(evt_type, payload:dict):
    log_item = {
        "ts": time.time(),
        "event": evt_type,
        "grade": cfg["grade"],
        "subject": cfg["subject"],
        **payload
    }
    st.session_state.event_log.append(log_item)

def is_cooling() -> bool:
    now = time.time()
    return now < cfg["cool_until"]

def set_cool(sec=60):
    cfg["cool_until"] = time.time() + sec

def stream_ai_call(sys_prompt:str, user_prompt:str, temperature=0.4):
    if is_cooling():
        return None, "请求过于频繁，请稍后再试"
    try:
        stream = client.chat.completions.create(
            model=MODEL_ID,
            messages=[{"role":"system","content":sys_prompt},{"role":"user","content":user_prompt}],
            temperature=temperature,
            stream=True
        )
        full = ""
        box = st.empty()
        for chunk in stream:
            if chunk.choices and chunk.choices[0].delta.content:
                full += chunk.choices[0].delta.content
                box.markdown(full)
        return full, None
    except Exception as e:
        return None, f"接口异常：{str(e)}"

def detect_ask_answer(text:str) -> bool:
    kw = ["直接告诉我答案","给我答案","算出来","求结果","告诉我选什么","直接解这道题"]
    return any(k in text for k in kw)

def detect_full_note_request(text:str) -> bool:
    kw = ["帮我写完整笔记","直接写笔记","生成完整笔记","全部写好"]
    return any(k in text for k in kw)

# ===================== 导出工具 =====================
def strip_md(t: str) -> str:
    if not t:
        return ""
    t = re.sub(r"^#+\s*", "", t, flags=re.M)
    t = t.replace("**", "").replace("__", "").replace("`", "")
    t = re.sub(r"^\s*[-*]\s+", "• ", t, flags=re.M)
    return t.strip()

def export_docx(title: str, sections: list) -> bytes:
    doc = Document()
    doc.add_heading(title, level=1)
    for sec in sections:
        h = sec.get("heading")
        c = strip_md(sec.get("content", ""))
        if h:
            doc.add_heading(h, level=2)
        if c:
            for line in c.split("\n"):
                doc.add_paragraph(line)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def export_xlsx(headers: list, rows: list, sheet_name="记录") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(headers)
    for r in rows:
        ws.append([strip_md(str(x)) if isinstance(x, str) else x for x in r])
    for i, col in enumerate(ws.columns):
        width = max((len(str(c.value)) if c.value else 0) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 12), 80)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# ===================== 题目引导模块 =====================
def render_question_module():
    with st.container():
        st.subheader("题目思路引导")
        qs = st.session_state["q_session"]

        uploaded_file = st.file_uploader("导入题目文本文件", type=["txt","md"])
        if uploaded_file is not None:
            file_content = uploaded_file.read().decode("utf-8")
            qs["question"] = file_content

        qs["question"] = st.text_area("", value=qs["question"], height=120, disabled=False, label_visibility="collapsed")

        st.markdown('<span class="muted-text">写下你的想法：想到了什么，有什么思路？</span>', unsafe_allow_html=True)
        student_input = st.text_area("", value=qs["student_answer"], height=140, label_visibility="collapsed")
        qs["student_answer"] = student_input

        st.write("")
        col1, col2, col3 = st.columns([1,1,1])
        with col1:
            btn_next = st.button("给我下一步提示", use_container_width=True)
        with col2:
            btn_reset = st.button("重置本对话", use_container_width=True, type="secondary")
        with col3:
            btn_review = st.button("进入复盘(第5级)", use_container_width=True, type="secondary")

        if btn_reset:
            qs["level"] = 0
            qs["history"] = []
            qs["student_answer"] = ""
            st.rerun()

        if btn_review:
            qs["level"] = 5
            st.rerun()

        if btn_next and student_input.strip() != "":
            chat_history = ""
            for item in qs["history"]:
                chat_history += f"学生：{item['student']}\n引导：{item['ai']}\n"

            sys_prompt = """
你是一名启发式辅导助手，严格遵守下面规则：
1. 绝对不能直接算出题目的最终答案，不给出数值结果，不完整解出题目；
2. 不替学生计算、不列出完整解方程步骤；
3. 只使用提问、点拨、指出思维漏洞、引导分类的方式启发学生自己思考；
4. 根据学生当前给出的思路，针对性追问，引导他发现自己哪里考虑不周；
5. 语气平静克制，简洁直白，不要夸赞、客套话，不要多余铺垫；
6. 尽量少用专业术语；如果必须使用术语，紧跟着用简单口语解释；
7. 如果学生思路跑偏，平和指出方向问题，继续引导，不要直接给出结论；
8. 禁止出现“答案是”“解得”“x=”“a=”这类字样。
            """
            user_prompt = f"""
题目：{qs["question"]}
历史对话：
{chat_history}
学生最新想法：{student_input}
请输出一轮启发引导：
            """
            resp = client.chat.completions.create(
                model=MODEL_ID,
                messages=[
                    {"role":"system", "content": sys_prompt},
                    {"role":"user", "content": user_prompt}
                ],
                temperature=0.3
            )
            ai_reply = resp.choices[0].message.content

            qs["history"].append({
                "student": student_input,
                "ai": ai_reply
            })
            qs["level"] += 1
            st.rerun()

        st.divider()
        st.markdown("**AI启发提示：**")
        if len(qs["history"]) > 0:
            last = qs["history"][-1]
            st.write(last["ai"])
            st.info("你可以继续在上方输入框补充你的新思考，再次点击【给我下一层提示】继续提问")

        # ---------- 导出 ----------
        if qs["question"].strip() or len(qs["history"]) > 0:
            sections = [{"heading":"题目", "content": qs["question"]}]
            for i, item in enumerate(qs["history"], start=1):
                sections.append({"heading": f"第{i}轮 · 学生想法", "content": item["student"]})
                sections.append({"heading": f"第{i}轮 · AI启发引导", "content": item["ai"]})
            rows = [[i, item["student"], item["ai"]] for i, item in enumerate(qs["history"], start=1)]
            if not rows:
                rows = [[0, qs["question"], ""]]

            st.write("")
            ec1, ec2 = st.columns(2)
            with ec1:
                st.download_button(
                    "导出对话为 Word",
                    export_docx("题目思路引导 · 完整对话记录", sections),
                    file_name="题目思路引导_对话记录.docx",
                    mime=DOCX_MIME,
                    use_container_width=True,
                    key="q_docx"
                )
            with ec2:
                st.download_button(
                    "导出对话为 Excel",
                    export_xlsx(["轮次", "学生想法", "AI启发引导"], rows, "题目引导"),
                    file_name="题目思路引导_对话记录.xlsx",
                    mime=XLSX_MIME,
                    use_container_width=True,
                    key="q_xlsx"
                )

# ===================== 知识点梳理模块 =====================
def render_knowledge_module():
    with st.container():
        st.markdown('<div class="card-wrap">', unsafe_allow_html=True)
        st.subheader("知识点梳理")
        ks = st.session_state.k_session

        st.markdown('<span class="muted-text">输入知识点/专题/需要辨析的概念</span>', unsafe_allow_html=True)
        ks["input_text"] = st.text_input("", value=ks["input_text"], label_visibility="collapsed")
        mode_sel = st.radio("工作模式", ["提纲生成","概念辨析","单元专题框架"], horizontal=True)
        ks["mode"] = mode_sel
        btn_gen = st.button("生成知识框架素材", disabled=len(ks["input_text"].strip())<3 or is_cooling())

        if btn_gen:
            if detect_full_note_request(ks["input_text"]):
                add_event("detect_fullnote", {})
                st.error("我不能直接为你生成完整可抄写的笔记，请输入知识点主题，由我输出空白框架，你自行填充。")
                set_cool(20)
                st.rerun()
            mode_instr = {
                "提纲生成":"只输出结构化空白提纲要点，不要填充完整内容，留给学生填写，末尾附带思辨思考题。",
                "概念辨析":"针对输入的多个概念做双向对比：定义、适用条件、易混淆点、反例；禁止单向长篇讲解，不输出完整成品笔记。",
                "单元专题框架":"输出单元专题层级空白模块框架，只留标题空位，不填充细节内容，末尾附带思辨思考题。"
            }
            sys_p = f"""你是学习助手，面向{cfg['curriculum']} {cfg['grade']} {cfg['subject']}学生。
硬性约束：禁止生成完整可直接抄写的成品笔记，只输出框架/提纲素材，学生自己填充内容。
语气简洁平实，少用专业术语，术语附带通俗解释。
{mode_instr[ks['mode']]}
            """
            usr_p = f"用户输入：{ks['input_text']}"
            res, err = stream_ai_call(sys_p, usr_p)
            if err:
                st.error(err)
            else:
                ks["ai_result"] = res
                add_event("knowledge_gen", {"mode":ks["mode"]})
                st.rerun()

        if ks["ai_result"]:
            st.divider()
            st.markdown(ks["ai_result"])

            col_imp, col_w, col_x = st.columns(3)
            with col_imp:
                if st.button("把本框架素材导入笔记", use_container_width=True):
                    note_id = len(st.session_state.note_store)
                    new_note = {
                        "note_id": note_id,
                        "title": f"知识点框架_{note_id}",
                        "content": f"【知识点框架素材】\n{ks['ai_result']}",
                        "source":"knowledge_import",
                        "version_list": [{"content":f"【知识点框架素材】\n{ks['ai_result']}"}]
                    }
                    st.session_state.note_store.append(new_note)
                    st.success(f"素材已新建笔记 ID={note_id}")
            with col_w:
                st.download_button(
                    "导出为 Word",
                    export_docx(
                        "知识点梳理记录",
                        [
                            {"heading":"知识点/专题输入", "content": ks["input_text"]},
                            {"heading":"工作模式", "content": ks["mode"]},
                            {"heading":"AI 生成框架素材", "content": ks["ai_result"]}
                        ]
                    ),
                    file_name="知识点梳理.docx",
                    mime=DOCX_MIME,
                    use_container_width=True,
                    key="k_docx"
                )
            with col_x:
                st.download_button(
                    "导出为 Excel",
                    export_xlsx(
                        ["知识点输入", "工作模式", "AI生成框架素材"],
                        [[ks["input_text"], ks["mode"], ks["ai_result"]]],
                        "知识点梳理"
                    ),
                    file_name="知识点梳理.xlsx",
                    mime=XLSX_MIME,
                    use_container_width=True,
                    key="k_xlsx"
                )
        st.markdown('</div>', unsafe_allow_html=True)

# ===================== 在线笔记模块 =====================
def render_note_module():
    with st.container():
        st.markdown('<div class="card-wrap">', unsafe_allow_html=True)
        st.subheader("在线笔记")
        note_list = st.session_state.note_store
        opt = ["新建笔记"] + [f'[{n["note_id"]}] {n["title"]}' for n in note_list]
        sel = st.selectbox("选择笔记", opt)
        current_note = None
        if sel == "新建笔记":
            st.markdown('<span class="muted-text">笔记标题</span>', unsafe_allow_html=True)
            nt = st.text_input("", label_visibility="collapsed")
            st.markdown('<span class="muted-text">笔记正文内容</span>', unsafe_allow_html=True)
            nc = st.text_area("", height=260, label_visibility="collapsed")
            btn_save_new = st.button("保存新建笔记", disabled=len(nt.strip())<1)
            if btn_save_new:
                nid = len(note_list)
                obj = {
                    "note_id":nid,
                    "title":nt,
                    "content":nc,
                    "source":"manual_create",
                    "version_list":[{"content":nc}]
                }
                note_list.append(obj)
                add_event("note_new", {"note_id":nid})
                st.success(f"已保存，笔记ID {nid}")
        else:
            idx = int(sel.split("]")[0].strip("["))
            for item in note_list:
                if item["note_id"] == idx:
                    current_note = item
                    break
            if current_note:
                st.markdown('<span class="muted-text">笔记标题</span>', unsafe_allow_html=True)
                current_note["title"] = st.text_input("", value=current_note["title"], label_visibility="collapsed")
                st.markdown('<span class="muted-text">笔记正文（编辑修改）</span>', unsafe_allow_html=True)
                current_note["content"] = st.text_area("", value=current_note["content"], height=300, label_visibility="collapsed")
                col_a, col_b, col_c = st.columns(3)
                with col_a:
                    if st.button("保存修改 & 创建版本快照"):
                        current_note["version_list"].append({"content":current_note["content"]})
                        add_event("note_save_edit", {"note_id":current_note["note_id"]})
                        st.success("已保存，生成新版本快照")
                with col_b:
                    btn_polish = st.button("AI辅助润色（仅优化语句，不重写）", disabled=len(current_note["content"].strip())<10 or is_cooling())
                with col_c:
                    ver_idx = st.selectbox("恢复历史版本", options=list(range(len(current_note["version_list"]))))
                    if st.button("执行恢复"):
                        sel_ver = current_note["version_list"][ver_idx]
                        current_note["content"] = sel_ver["content"]
                        st.rerun()
                if btn_polish:
                    sys_p = """你是笔记润色助手。只优化语句通顺度、排版逻辑。严禁大面积重写、不能替换学生原有核心想法，不能替学生写新内容。语言平实简洁。润色结束输出1‑2个思辨思考题。"""
                    usr_p = f"笔记原文：{current_note['content']}"
                    out, err = stream_ai_call(sys_p, usr_p)
                    if err:
                        st.error(err)
                    else:
                        st.markdown("### 润色预览（需要手动确认保存才会写入笔记）")
                        st.markdown(out)
                        add_event("note_polish", {"note_id":current_note["note_id"]})

        # ---------- 导出全部笔记 ----------
        if note_list:
            st.divider()
            st.markdown('<span class="muted-text">导出全部笔记（含各版本快照）</span>', unsafe_allow_html=True)
            sections = []
            for n in note_list:
                sections.append({"heading": f"笔记 {n['note_id']} · {n['title']}", "content": n["content"]})
                for vi, v in enumerate(n["version_list"], start=1):
                    sections.append({"heading": f"笔记 {n['note_id']} · 版本 {vi}", "content": v["content"]})
            rows = []
            for n in note_list:
                for vi, v in enumerate(n["version_list"], start=1):
                    rows.append([n["note_id"], n["title"], vi, v["content"]])

            ec1, ec2 = st.columns(2)
            with ec1:
                st.download_button(
                    "导出全部笔记为 Word",
                    export_docx("在线笔记 · 全部记录", sections),
                    file_name="在线笔记_全部.docx",
                    mime=DOCX_MIME,
                    use_container_width=True,
                    key="n_docx"
                )
            with ec2:
                st.download_button(
                    "导出全部笔记为 Excel",
                    export_xlsx(["笔记ID", "标题", "版本号", "内容"], rows, "笔记记录"),
                    file_name="在线笔记_全部.xlsx",
                    mime=XLSX_MIME,
                    use_container_width=True,
                    key="n_xlsx"
                )
        st.markdown('</div>', unsafe_allow_html=True)

# ===================== 侧边栏 =====================
with st.sidebar:
    bg_type = st.selectbox("背景", ["纯色","自定义图片"], index=["纯色","自定义图片"].index(st.session_state.bg_mode))
    preset_colors = {
        "浅灰": "#f7f8fa",
        "米黄": "#f8f6ef",
        "淡蓝": "#f2f7fc",
        "浅绿": "#edf7f2",
        "浅紫": "#f3f0f9",
        "深灰": "#333333"
    }
    avg_r, avg_g, avg_b = hex_to_rgb(st.session_state.bg_color)
    img_b64 = None

    if bg_type == "纯色":
        st.session_state.bg_mode = "纯色"
        selected_color_name = None
        for name, c in preset_colors.items():
            if c == st.session_state.bg_color:
                selected_color_name = name
        color_opt_list = list(preset_colors.keys())
        color_opt_list.append("自定义取色")
        color_sel = st.selectbox("选择纯色", color_opt_list, index=color_opt_list.index(selected_color_name if selected_color_name else "自定义取色"))
        if color_sel != "自定义取色":
            st.session_state.bg_color = preset_colors[color_sel]
        else:
            st.session_state.bg_color = st.color_picker("自定义取色", st.session_state.bg_color)
        avg_r, avg_g, avg_b = hex_to_rgb(st.session_state.bg_color)
    else:
        st.session_state.bg_mode = "自定义图片"
        img_file = st.file_uploader("上传背景图片", type=["png","jpg","jpeg"])
        if img_file is not None:
            img = Image.open(img_file).convert("RGB")
            st.session_state.bg_image = img
            avg_r, avg_g, avg_b = get_image_avg_color(img)
            import base64
            from io import BytesIO
            buf = BytesIO()
            img.save(buf, format="PNG")
            img_b64 = base64.b64encode(buf.getvalue()).decode()
        elif st.session_state.bg_image is not None:
            img = st.session_state.bg_image
            avg_r, avg_g, avg_b = get_image_avg_color(img)
            import base64
            from io import BytesIO
            buf = BytesIO()
            img.save(buf, format="PNG")
            img_b64 = base64.b64encode(buf.getvalue()).decode()
        st.caption("按钮、卡片色调自动提取图片平均色")

    cfg["curriculum"] = st.selectbox("课程体系", ["国内课程","国际课程"])
    cfg["grade"] = st.selectbox("年级", ["初一","初二","初三","高一","高二","高三"])
    cfg["subject"] = st.selectbox("学科", ["数学","物理","化学","经济","语文","英语","道法","历史"])
    cfg["intensity"] = st.selectbox("启发强度", ["少","标准","多"])
    cfg["思辨追问开关"] = st.checkbox("开启思辨追问", value=cfg["思辨追问开关"])
    st.caption("⚠️ 刷新页面数据全部丢失，背景图片会话临时存储")

apply_theme(avg_r, avg_g, avg_b, img_b64)

# 柔和风险提示
st.caption("⚠️ AI生成内容可能存在错误，请自行辨别；AI仅作启发，请独立思考并核对正误。")

# 标签头部行
col_q, col_k, col_n = st.columns([1,1,1])
selected = st.session_state.active_tab
with col_q:
    if st.button("题目思路引导", use_container_width=True, type="primary" if selected == "q" else "secondary"):
        st.session_state.active_tab = "q"
        st.rerun()
with col_k:
    if st.button("知识点梳理", use_container_width=True, type="primary" if selected == "k" else "secondary"):
        st.session_state.active_tab = "k"
        st.rerun()
with col_n:
    if st.button("在线笔记", use_container_width=True, type="primary" if selected == "n" else "secondary"):
        st.session_state.active_tab = "n"
        st.rerun()
st.write("")

if selected == "q":
    render_question_module()
elif selected == "k":
    render_knowledge_module()
elif selected == "n":
    render_note_module()
