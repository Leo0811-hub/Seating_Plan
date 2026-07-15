import streamlit as st
import json
import os
from datetime import datetime
from io import BytesIO

import pandas as pd

# Supabase 是可选的（本地开发时可能未安装）
try:
    from supabase import create_client, Client
    HAS_SUPABASE = True
except ImportError:
    HAS_SUPABASE = False

# ==================== Page Config ====================
st.set_page_config(
    page_title="实习生座位表",
    page_icon="🪑",
    layout="wide",
)

# ==================== Constants ====================
ROWS = 9
COLS = 6
SUPABASE_TABLE = "seats"
ADMIN_PASSWORD = "8888"

# 本地 JSON 路径（Supabase 不可用时的 fallback）
LOCAL_DATA_DIR = "data"
LOCAL_SEATS_FILE = os.path.join(LOCAL_DATA_DIR, "seats.json")


# ==================== Supabase Client ====================
def get_supabase() -> "Client | None":
    """初始化 Supabase 客户端。配置了 secrets 且安装过 supabase 包时才可用。"""
    if not HAS_SUPABASE:
        return None
    try:
        url = st.secrets.get("SUPABASE_URL", "")
        key = st.secrets.get("SUPABASE_KEY", "")
        if url and key:
            return create_client(url, key)
    except Exception:
        pass
    return None


# ==================== Data Functions ====================
def get_default_seats() -> list[list[str]]:
    """生成空座位表。"""
    seats: list[list[str]] = []
    for _ in range(ROWS):
        seats.append([""] * COLS)
    return seats


def load_seats() -> list[list[str]]:
    """
    加载座位表：Supabase → 本地 JSON → 默认空表。
    优先读 Supabase 保证多人实时同步；Supabase 不可用时降级到本地文件。
    """
    # 1️⃣ 优先从 Supabase 加载
    supabase = get_supabase()
    if supabase:
        try:
            result = supabase.table(SUPABASE_TABLE).select("data").eq("id", 1).execute()
            if result.data:
                data = result.data[0].get("data")
                if data and len(data) == ROWS and all(len(r) == COLS for r in data):
                    return data
        except Exception:
            pass

    # 2️⃣ 降级：本地 JSON 文件
    if os.path.exists(LOCAL_SEATS_FILE):
        try:
            with open(LOCAL_SEATS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if len(data) == ROWS and all(len(r) == COLS for r in data):
                return data
        except (json.JSONDecodeError, Exception):
            pass

    # 3️⃣ 兜底：返回空表
    return get_default_seats()


def save_seats(seats: list[list[str]]) -> None:
    """
    保存座位表：同时写 Supabase 和本地 JSON。
    Supabase 写入失败不影响本地保存。
    """
    # 始终写本地（保证 Supabase 挂了也不丢数据）
    os.makedirs(LOCAL_DATA_DIR, exist_ok=True)
    with open(LOCAL_SEATS_FILE, "w", encoding="utf-8") as f:
        json.dump(seats, f, ensure_ascii=False, indent=2)

    # 同步到 Supabase
    supabase = get_supabase()
    if supabase:
        try:
            supabase.table(SUPABASE_TABLE).upsert(
                {"id": 1, "data": seats}
            ).execute()
        except Exception:
            pass


def build_excel_bytes(seats: list[list[str]]) -> bytes:
    """生成 Excel 文件（明细 sheet + 矩阵 sheet）。"""
    # Sheet 1: 明细
    detail_rows: list[dict] = []
    for row_idx, row in enumerate(seats):
        for col_idx, name in enumerate(row):
            detail_rows.append({
                "行": row_idx + 1,
                "列": col_idx + 1,
                "姓名": name if name else "",
                "状态": "已占用" if name else "空位",
            })
    df_detail = pd.DataFrame(detail_rows)

    # Sheet 2: 矩阵视图
    matrix_rows: list[dict] = []
    for row_idx, row in enumerate(seats):
        row_dict: dict = {"行": f"第{row_idx + 1}行"}
        for col_idx, name in enumerate(row):
            row_dict[f"第{col_idx + 1}列"] = name if name else "（空）"
        matrix_rows.append(row_dict)
    df_matrix = pd.DataFrame(matrix_rows)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_detail.to_excel(writer, index=False, sheet_name="座位明细")
        df_matrix.to_excel(writer, index=False, sheet_name="座位矩阵")
    output.seek(0)
    return output.getvalue()


# ==================== Session State ====================
if "seats" not in st.session_state:
    st.session_state.seats = load_seats()
if "editing_seat" not in st.session_state:
    st.session_state.editing_seat = None
if "clear_confirm" not in st.session_state:
    st.session_state.clear_confirm = False
if "admin_authenticated" not in st.session_state:
    st.session_state.admin_authenticated = False


# ==================== Helpers ====================
def total_seats(seats: list[list[str]]) -> int:
    return sum(len(row) for row in seats)


def filled_seats(seats: list[list[str]]) -> int:
    return sum(1 for row in seats for name in row if name)


# ==================== Sidebar ====================
st.sidebar.title("🪑 实习生座位表")

page = st.sidebar.radio(
    "导航",
    ["前台 · 填写座位", "管理后台"],
    label_visibility="collapsed",
)

st.sidebar.divider()
t = total_seats(st.session_state.seats)
f = filled_seats(st.session_state.seats)
st.sidebar.metric("已占用", f"{f} / {t}")

# ==================== Page: 前台 · 填写座位 ====================
if page == "前台 · 填写座位":
    st.title("🏢 实习生座位表")
    st.caption("点击任意座位按钮来填写或修改实习生姓名")
    st.info("📌 紧贴着合照树的为第 **1** 行，贴着窗户的那一列为第 **1** 列")

    # 刷新按钮：从 Supabase 重新拉取数据
    col_title, col_refresh = st.columns([6, 1])
    with col_refresh:
        if st.button("🔄 刷新", use_container_width=True):
            st.session_state.seats = load_seats()
            st.rerun()

    seats = st.session_state.seats

    # ----- 渲染座位网格 -----
    clicked_seat: tuple[int, int] | None = None

    for row_idx, row in enumerate(seats):
        num_cols = len(row)
        col_ratios = [0.6] + [1] * num_cols
        cols = st.columns(col_ratios)

        with cols[0]:
            st.markdown(
                f"<div style='padding-top:10px;text-align:center;"
                f"font-weight:700;color:#999;font-size:14px;'>"
                f"第{row_idx + 1}行</div>",
                unsafe_allow_html=True,
            )

        for col_idx, name in enumerate(row):
            with cols[col_idx + 1]:
                if name:
                    label = f"🪑 {name}"
                    help_text = f"第{row_idx + 1}行 · 第{col_idx + 1}列 — 当前：{name}"
                else:
                    label = "➕ 空位"
                    help_text = f"第{row_idx + 1}行 · 第{col_idx + 1}列 — 空位"

                if st.button(
                    label,
                    key=f"seat_{row_idx}_{col_idx}",
                    use_container_width=True,
                    type="primary" if name else "secondary",
                    help=help_text,
                ):
                    clicked_seat = (row_idx, col_idx)

    # ----- 处理座位点击 -----
    if clicked_seat is not None:
        r, c = clicked_seat
        # 点击时重新加载最新数据，再进入编辑
        st.session_state.seats = load_seats()
        st.session_state.editing_seat = (r, c)
        edit_key = f"edit_name_{r}_{c}"
        st.session_state[edit_key] = st.session_state.seats[r][c]
        st.rerun()

    # ----- 编辑区域 -----
    if st.session_state.editing_seat is not None:
        r, c = st.session_state.editing_seat
        edit_key = f"edit_name_{r}_{c}"

        st.divider()
        st.subheader(f"✏️ 编辑 — 第 {r + 1} 行 · 第 {c + 1} 列")

        col_input, col_save, col_clear, col_cancel = st.columns([3, 1, 1, 1])

        with col_input:
            st.text_input(
                "实习生姓名",
                key=edit_key,
                placeholder="请输入姓名…",
                label_visibility="collapsed",
            )

        with col_save:
            if st.button("✅ 保存", use_container_width=True, type="primary"):
                new_name = st.session_state.get(edit_key, "").strip()
                # 保存前重新加载，合并后再写，减少覆盖风险
                latest = load_seats()
                latest[r][c] = new_name
                st.session_state.seats = latest
                save_seats(latest)
                st.session_state.editing_seat = None
                st.session_state.pop(edit_key, None)
                st.rerun()

        with col_clear:
            if st.button("🗑️ 清空", use_container_width=True):
                latest = load_seats()
                latest[r][c] = ""
                st.session_state.seats = latest
                save_seats(latest)
                st.session_state.editing_seat = None
                st.session_state.pop(edit_key, None)
                st.rerun()

        with col_cancel:
            if st.button("↩️ 取消", use_container_width=True):
                st.session_state.editing_seat = None
                st.session_state.pop(edit_key, None)
                st.rerun()

    # ----- 底部统计 -----
    st.divider()
    c1, c2, c3 = st.columns(3)
    c1.metric("总座位", total_seats(seats))
    c2.metric("已占用", filled_seats(seats))
    c3.metric("空位", total_seats(seats) - filled_seats(seats))

# ==================== Page: 管理后台 ====================
else:
    # ----- 未登录 -----
    if not st.session_state.admin_authenticated:
        st.title("🔒 管理后台登录")
        st.markdown("请输入管理员密码以访问后台功能。")

        col1, col2 = st.columns([3, 1])
        with col1:
            pwd = st.text_input(
                "管理员密码",
                type="password",
                key="admin_pwd_input",
                placeholder="请输入密码…",
                label_visibility="collapsed",
            )
        with col2:
            if st.button("🔑 登录", use_container_width=True, type="primary"):
                if pwd == ADMIN_PASSWORD:
                    st.session_state.admin_authenticated = True
                    st.session_state.pop("admin_pwd_input", None)
                    st.rerun()
                else:
                    st.error("密码错误，请重试。")

    # ----- 已登录 -----
    else:
        st.title("⚙️ 管理后台")

        seats = st.session_state.seats
        t_seats = total_seats(seats)
        f_seats = filled_seats(seats)

        if st.sidebar.button("🚪 退出后台", use_container_width=True):
            st.session_state.admin_authenticated = False
            st.rerun()

        # 统计卡片
        c1, c2, c3 = st.columns(3)
        c1.metric("总座位数", t_seats)
        c2.metric("已占用", f_seats)
        c3.metric("空位", t_seats - f_seats)

        st.divider()

        # 操作按钮
        col_left, col_right = st.columns(2)

        with col_left:
            if not st.session_state.clear_confirm:
                if st.button("🗑️ 一键清空所有座位", use_container_width=True, type="secondary"):
                    st.session_state.clear_confirm = True
                    st.rerun()
            else:
                st.warning("⚠️ 确认清空 **所有** 座位？此操作不可撤销！")
                cc1, cc2 = st.columns(2)
                with cc1:
                    if st.button("✅ 确认清空", use_container_width=True, type="primary"):
                        empty = get_default_seats()
                        st.session_state.seats = empty
                        save_seats(empty)
                        st.session_state.clear_confirm = False
                        st.success("已清空所有座位！")
                        st.rerun()
                with cc2:
                    if st.button("❌ 取消操作", use_container_width=True):
                        st.session_state.clear_confirm = False
                        st.rerun()

        with col_right:
            excel_data = build_excel_bytes(seats)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            st.download_button(
                label="📥 导出 Excel",
                data=excel_data,
                file_name=f"实习生座位表_{timestamp}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

        st.divider()

        # 占用明细
        st.subheader("📋 座位占用明细")

        occupied = []
        for row_idx, row in enumerate(seats):
            for col_idx, name in enumerate(row):
                if name:
                    occupied.append({"行": row_idx + 1, "列": col_idx + 1, "姓名": name})

        if occupied:
            df = pd.DataFrame(occupied)
            st.dataframe(df, use_container_width=True, hide_index=True)
        else:
            st.info("当前没有任何座位被占用。")
