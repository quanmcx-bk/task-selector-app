from __future__ import annotations

import hashlib
import html
import inspect
import math
import re
import unicodedata
from collections import OrderedDict
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from typing import Any, Callable, Iterable

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter


# ============================================================
# 1. CẤU HÌNH CHUNG
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_TEMPLATE_PATH = BASE_DIR / "jira_template.xlsx"
LOGO_PATH = BASE_DIR / "logo-thuong-hieu-karofi.png"

EXPECTED_SHEETS = [
    "PP",
    "CC",
    "EV - S0",
    "EV - S1",
    "DV - S2",
    "DV - S3",
    "SX - T0",
    "SX - T1",
    "SX - SOP",
]

STAGE_EPIC_LABELS = {
    "PP": "Giai đoạn PP",
    "CC": "Giai đoạn CC",
    "EV - S0": "Giai đoạn EV (S0)",
    "EV - S1": "Giai đoạn EV (S1)",
    "DV - S2": "Giai đoạn DV (S2)",
    "DV - S3": "Giai đoạn DV (S3)",
    "SX - T0": "Giai đoạn SX (T0)",
    "SX - T1": "Giai đoạn SX (T1)",
    "SX - SOP": "Giai đoạn SX (SOP)",
}

# 17 cột xuất Jira: BẮT BUỘC đúng tên + đúng thứ tự theo template yêu cầu.
JIRA_COLUMNS = [
    "Epic Name",
    "Tên đầu viêc",
    "Description",
    "Loại Issue",
    "Mã DA",
    "Tên DA",
    "Trạng thái",
    "Loại DA",
    "Project Lead (PM)",
    "Reporter",
    "Assignee",
    "Ưu tiên",
    "Epic Link",
    "Start Date",
    "Due Date (KH)",
    "Due Date",
    "Story Point",
]

# Khai báo mapping thủ công cho sheet đặc biệt khi cần.
# Giá trị cột có thể là số 1-based hoặc chữ Excel, ví dụ "A", "B", "H".
SHEET_COLUMN_OVERRIDES: dict[str, dict[str, str | int]] = {
    # "PP": {
    #     "group": "A",
    #     "stt": "B",
    #     "content": "C",
    #     "objective": "D",
    #     "R": "E",
    #     "A": "F",
    #     "C": "G",
    #     "I": "H",
    # },
}

HEADER_ALIASES = {
    "group": {
        "group",
        "nhom",
        "nhom cong viec",
        "phan nhom",
        "workstream",
        "hang muc",
        "hang muc lon",
        "chu de",
        "category",
        "giai doan",
    },
    "stt": {
        "stt",
        "so thu tu",
        "tt",
        "no",
        "no.",
        "number",
        "id",
    },
    "content": {
        "content",
        "noi dung",
        "noi dung cong viec",
        "cong viec",
        "ten cong viec",
        "task",
        "task name",
        "action",
        "action item",
        "deliverable",
        "mo ta cong viec",
        "hoat dong",
    },
    "objective": {
        "objective",
        "muc tieu",
        "muc dich",
        "ket qua mong doi",
        "ket qua",
        "outcome",
        "output",
        "dau ra",
        "yeu cau dau ra",
    },
    "R": {
        "r",
        "responsible",
        "thuc hien",
        "nguoi thuc hien",
        "chu tri",
        "pic",
    },
    "A": {
        "a",
        "accountable",
        "phe duyet",
        "nguoi phe duyet",
        "chiu trach nhiem",
    },
    "C": {
        "c",
        "consulted",
        "tham van",
        "tham khao",
        "phoi hop",
    },
    "I": {
        "i",
        "informed",
        "thong bao",
        "duoc thong bao",
        "nhan thong tin",
    },
    "raci": {
        "raci",
        "ma tran raci",
        "phan cong raci",
        "responsibility assignment matrix",
    },
}

PRIORITY_OPTIONS = ["Highest", "High", "Medium", "Low"]
STORY_POINT_OPTIONS = [1, 2, 3, 5, 8, 13]
DEFAULT_TASK_PRIORITY = "Medium"
DEFAULT_STORY_POINT = 3
DEFAULT_DURATION_DAYS = 3
EXPORT_SCOPE_CURRENT = "Chỉ giai đoạn đang xem"
EXPORT_SCOPE_ALL = "Các task đã tick ở mọi giai đoạn"

SOURCE_BYTES_KEY = "source_file_bytes"
SOURCE_NAME_KEY = "source_file_name"

USER_JIRA_FILENAMES = ("User Jira.xlsx", "user_jira.xlsx", "users_jira.xlsx")
USER_JIRA_BYTES_KEY = "user_jira_file_bytes"
USER_JIRA_NAME_KEY = "user_jira_file_name"
JIRA_USERS_SESSION_KEY = "jira_users"
JIRA_USERS_SOURCE_KEY = "jira_users_source"
JIRA_USERS_SIGNATURE_KEY = "jira_users_source_signature"
JIRA_USER_INDEX_SESSION_KEY = "jira_user_index"


def _callable_parameters(func: Callable[..., Any]) -> set[str]:
    try:
        return set(inspect.signature(func).parameters)
    except (TypeError, ValueError):
        return set()


# Streamlit mới hỗ trợ key/on_change cho expander. Bản cũ dùng toggle fallback.
_EXPANDER_PARAMETERS = _callable_parameters(st.expander)
KEYED_EXPANDER_SUPPORTED = {"key", "on_change"}.issubset(_EXPANDER_PARAMETERS)
_CONTAINER_PARAMETERS = _callable_parameters(st.container)
CONTAINER_HEIGHT_SUPPORTED = "height" in _CONTAINER_PARAMETERS

_STREAMLIT_FRAGMENT = getattr(st, "fragment", None)
_STREAMLIT_EXPERIMENTAL_FRAGMENT = getattr(st, "experimental_fragment", None)
FRAGMENT_SUPPORTED = callable(_STREAMLIT_FRAGMENT) or callable(
    _STREAMLIT_EXPERIMENTAL_FRAGMENT
)


def fragment(func: Callable[..., Any]) -> Callable[..., Any]:
    """Tương thích Streamlit mới/cũ; ưu tiên st.fragment, fallback experimental."""
    decorator = _STREAMLIT_FRAGMENT
    if not callable(decorator):
        decorator = _STREAMLIT_EXPERIMENTAL_FRAGMENT
    return decorator(func) if callable(decorator) else func


def gantt_refresh_pending_key(file_token: str) -> str:
    return f"gantt_refresh_pending::{file_token}"


def request_gantt_refresh(file_token: str) -> None:
    """Đánh dấu cần full rerun sau callback của widget nằm trong fragment.

    Không gọi st.rerun() trực tiếp trong callback. Callback chỉ cập nhật Session State
    rồi để fragment rerun tự nhiên; ngay đầu thân fragment, cờ này được consume và
    st.rerun() được gọi từ đúng context fragment để nâng thành full-app rerun.
    """
    if FRAGMENT_SUPPORTED:
        st.session_state[gantt_refresh_pending_key(file_token)] = True


def consume_gantt_refresh_and_rerun(file_token: str) -> None:
    """Nếu selection/date vừa đổi trong fragment, nâng rerun thành full app đúng 1 lần."""
    if not FRAGMENT_SUPPORTED:
        return

    key = gantt_refresh_pending_key(file_token)
    if not bool(st.session_state.pop(key, False)):
        return

    rerun = getattr(st, "rerun", None)
    if callable(rerun):
        # scope mặc định là app; gọi từ thân fragment là cách được Streamlit hỗ trợ.
        rerun()
        return

    experimental_rerun = getattr(st, "experimental_rerun", None)
    if callable(experimental_rerun):
        experimental_rerun()


# ============================================================
# 2. MODEL DỮ LIỆU
# ============================================================


@dataclass
class FlatTask:
    task_id: str
    sheet: str
    source_row: int
    group: str
    stt: str
    content: str
    objective: str
    R: str
    A: str
    C: str
    I: str


@dataclass(frozen=True)
class ProjectInfo:
    project_code: str
    project_name: str
    project_manager: str
    reporter: str
    start_date: date
    due_date: date
    project_category: str


@dataclass(frozen=True)
class JiraUser:
    full_name: str
    username: str


# ============================================================
# 3. HÀM TIỆN ÍCH
# ============================================================


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "X" if value else ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).rstrip("0").rstrip(".")

    text = str(value).replace("\xa0", " ").replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.split("\n")]
    while lines and not lines[0]:
        lines.pop(0)
    while lines and not lines[-1]:
        lines.pop()
    return "\n".join(lines).strip()


def normalize_text(value: Any) -> str:
    text = clean_text(value).lower()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def single_line(value: Any, fallback: str = "") -> str:
    text = clean_text(value)
    text = re.sub(r"\s+", " ", text).strip()
    return text or fallback


def slugify(value: str, default: str = "item") -> str:
    text = normalize_text(value)
    text = re.sub(r"[^a-z0-9]+", "-", text).strip("-")
    return text or default


def smart_join(*parts: Any, separator: str = " ") -> str:
    cleaned = [clean_text(part) for part in parts]
    return separator.join(part for part in cleaned if part).strip()


def make_task_id(stage: str, stt: str, content: str) -> str:
    """ID nghiệp vụ bắt buộc: độc lập với giai đoạn đang hiển thị."""
    return f"{clean_text(stage)}||{clean_text(stt)}||{clean_text(content)}"


JIRA_MONTH_ABBR = (
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
)


def format_jira_date(value: date) -> str:
    """Chuỗi ngày Jira ổn định, không phụ thuộc locale hệ điều hành."""
    if not isinstance(value, date):
        raise TypeError("format_jira_date() yêu cầu datetime.date")
    return f"{value.day:02d}/{JIRA_MONTH_ABBR[value.month - 1]}/{value.year % 100:02d}"


def format_gantt_date(value: date) -> str:
    """Giữ format hover Gantt cũ; không dùng format Jira cho phần biểu đồ."""
    return value.strftime("%Y-%m-%d")


def _find_user_jira_header(ws) -> tuple[int, int, int] | None:
    """Tìm dòng header + cột Full name/Username trong file danh mục Jira."""
    max_row = min(ws.max_row, 40)
    max_col = min(ws.max_column, 20)
    for row in range(1, max_row + 1):
        full_name_col = None
        username_col = None
        for col in range(1, max_col + 1):
            normalized = normalize_text(ws.cell(row, col).value)
            if normalized == "full name":
                full_name_col = col
            elif normalized == "username":
                username_col = col
        if full_name_col and username_col:
            return row, full_name_col, username_col
    return None


def _valid_jira_login(value: Any) -> bool:
    text = clean_text(value)
    normalized = normalize_text(text)
    return bool(
        text
        and "@" not in text
        and "inactive" not in normalized
        and normalized != "username"
    )


def _parse_user_jira_workbook(workbook) -> list[dict[str, str]]:
    """Parse workbook User Jira thành danh mục gọn, chỉ giữ user active + username."""
    parsed_users: list[dict[str, str]] = []

    for ws in workbook.worksheets:
        header = _find_user_jira_header(ws)
        if not header:
            continue
        header_row, full_name_col, username_col = header

        current_full_name = ""
        block_values: list[str] = []

        def flush_block() -> None:
            nonlocal current_full_name, block_values
            full_name = clean_text(current_full_name)
            values = [clean_text(value) for value in block_values if clean_text(value)]
            inactive = (
                "inactive" in normalize_text(full_name)
                or any("inactive" in normalize_text(value) for value in values)
            )
            username = next((value for value in values if _valid_jira_login(value)), "")
            if full_name and username and not inactive:
                parsed_users.append(
                    {
                        "username": username,
                        "full_name": full_name,
                        "label": full_name or username,
                    }
                )
            current_full_name = ""
            block_values = []

        for row in range(header_row + 1, ws.max_row + 1):
            full_name = clean_text(ws.cell(row, full_name_col).value)
            username_value = clean_text(ws.cell(row, username_col).value)

            if full_name:
                flush_block()
                current_full_name = full_name

            if current_full_name and username_value:
                block_values.append(username_value)

        flush_block()

    deduplicated: list[dict[str, str]] = []
    seen: set[str] = set()
    for item in parsed_users:
        username = clean_text(item.get("username"))
        key = username.casefold()
        if not username or key in seen:
            continue
        seen.add(key)
        full_name = clean_text(item.get("full_name"))
        deduplicated.append(
            {
                "username": username,
                "full_name": full_name,
                "label": full_name or username,
            }
        )

    deduplicated.sort(
        key=lambda item: (normalize_text(item["full_name"]), item["username"].casefold())
    )
    return deduplicated


@st.cache_data(show_spinner=False)
def load_jira_users(path: str) -> list[dict[str, str]]:
    """Load User Jira.xlsx theo path đúng 1 lần nhờ Streamlit cache.

    Kết quả chỉ chứa username + full_name + label; email và user Inactive bị loại.
    """
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        return _parse_user_jira_workbook(workbook)
    finally:
        workbook.close()


@st.cache_data(show_spinner=False)
def parse_user_jira_bytes(file_bytes: bytes) -> list[dict[str, str]]:
    """Fallback cho file User Jira upload; bytes cũng được cache theo nội dung."""
    workbook = load_workbook(BytesIO(file_bytes), data_only=True, read_only=True)
    try:
        return _parse_user_jira_workbook(workbook)
    finally:
        workbook.close()


@st.cache_data(show_spinner=False)
def _cached_jira_user_maps(
    records: tuple[tuple[str, str], ...],
) -> tuple[dict[str, dict[str, str]], dict[str, list[str]], dict[str, str]]:
    by_username: dict[str, dict[str, str]] = {}
    by_full_name: dict[str, list[str]] = {}
    display_by_username: dict[str, str] = {"": "— Để trống —"}
    for username, full_name in records:
        if not username:
            continue
        by_username[username.casefold()] = {
            "username": username,
            "full_name": full_name,
        }
        if full_name:
            by_full_name.setdefault(normalize_text(full_name), []).append(username)
        display_by_username[username] = (
            f"{full_name}  ·  {username}" if full_name else username
        )
    return by_username, by_full_name, display_by_username


def _build_jira_user_index(jira_users: list[dict[str, str]] | None) -> dict[str, Any]:
    records = tuple(
        (
            clean_text(item.get("username")),
            clean_text(item.get("full_name")),
        )
        for item in jira_users or []
        if clean_text(item.get("username"))
    )
    by_username, by_full_name, display_by_username = _cached_jira_user_maps(records)
    return {
        "by_username": by_username,
        "by_full_name": by_full_name,
        "display_by_username": display_by_username,
    }


def _get_jira_user_index(jira_users: list[dict[str, str]] | None) -> dict[str, Any]:
    index = st.session_state.get(JIRA_USER_INDEX_SESSION_KEY)
    if isinstance(index, dict) and index.get("by_username") is not None:
        return index
    index = _build_jira_user_index(jira_users)
    st.session_state[JIRA_USER_INDEX_SESSION_KEY] = index
    return index


def _jira_user_maps(
    jira_users: list[dict[str, str]] | None,
) -> tuple[dict[str, dict[str, str]], dict[str, list[str]]]:
    index = _get_jira_user_index(jira_users)
    return index["by_username"], index["by_full_name"]


def resolve_jira_username(
    value: Any,
    jira_users: list[dict[str, str]] | None,
    fallback: Any = "",
) -> str:
    """Đưa username/email/full name cũ về username login trong danh mục."""
    text = clean_text(value)
    if not jira_users:
        return text

    by_username, by_full_name = _jira_user_maps(jira_users)

    candidates = [text]
    if "@" in text:
        candidates.append(text.split("@", 1)[0].strip())

    for candidate in candidates:
        found = by_username.get(candidate.casefold())
        if found:
            return found["username"]

    full_name_matches = by_full_name.get(normalize_text(text), []) if text else []
    if len(full_name_matches) == 1:
        return full_name_matches[0]

    fallback_text = clean_text(fallback)
    if fallback_text and fallback_text != text:
        return resolve_jira_username(fallback_text, jira_users)
    return ""


def jira_user_display(
    username: str,
    jira_users: list[dict[str, str]] | None,
) -> str:
    if not username:
        return "— Để trống —"
    index = _get_jira_user_index(jira_users)
    return index["display_by_username"].get(clean_text(username), clean_text(username))


def jira_user_short_display(
    username: str,
    jira_users: list[dict[str, str]] | None,
) -> str:
    """Text nhẹ trên task row: ưu tiên Full name, fallback username."""
    if not username:
        return "—"
    by_username, _ = _jira_user_maps(jira_users)
    record = by_username.get(clean_text(username).casefold())
    if not record:
        return clean_text(username)
    return clean_text(record.get("full_name")) or record["username"]


def jira_user_options(jira_users: list[dict[str, str]] | None) -> list[str]:
    return [
        "",
        *[
            clean_text(item.get("username"))
            for item in jira_users or []
            if clean_text(item.get("username"))
        ],
    ]


def render_jira_user_selectbox(
    container: Any,
    label: str,
    *,
    key: str,
    jira_users: list[dict[str, str]],
    current_value: Any = "",
    on_change: Callable[..., Any] | None = None,
    args: tuple[Any, ...] = (),
    help: str | None = None,
) -> str:
    """Selectbox full-list chỉ dùng cho PM/Reporter dự án và bulk, không dùng per-row."""
    options = jira_user_options(jira_users)
    canonical = resolve_jira_username(current_value, jira_users)
    current_state = resolve_jira_username(st.session_state.get(key), jira_users)
    desired = current_state or canonical
    if desired not in options:
        desired = ""
    if key not in st.session_state or st.session_state.get(key) != desired:
        st.session_state[key] = desired

    display_map = _get_jira_user_index(jira_users)["display_by_username"]

    kwargs: dict[str, Any] = {
        "label": label,
        "options": options,
        "key": key,
        "format_func": lambda username: display_map.get(username, username),
        "help": help,
    }
    if on_change is not None:
        kwargs["on_change"] = on_change
        kwargs["args"] = args
    return container.selectbox(**kwargs)


def _store_jira_users_in_session(
    users: list[dict[str, str]],
    *,
    source_name: str,
    source_signature: str,
) -> tuple[list[dict[str, str]], str]:
    st.session_state[JIRA_USERS_SESSION_KEY] = users
    st.session_state[JIRA_USERS_SOURCE_KEY] = source_name
    st.session_state[JIRA_USERS_SIGNATURE_KEY] = source_signature
    st.session_state[JIRA_USER_INDEX_SESSION_KEY] = _build_jira_user_index(users)
    return users, source_name


def load_user_jira_directory() -> tuple[list[dict[str, str]], str]:
    """Load danh mục một lần/session; cache_data chịu trách nhiệm tránh parse lại.

    Ưu tiên upload mới nếu user chủ động chọn; nếu không, dùng danh mục đã lưu trong
    session. Lần đầu mới dò file cạnh app.py.
    """
    uploaded = st.sidebar.file_uploader(
        "Danh mục User Jira",
        type=["xlsx"],
        key="user_jira_file_uploader",
        help=(
            "App cache danh mục User Jira. Task row không render full user list; "
            "chỉ khi bấm Đổi mới mở picker."
        ),
    )

    cached_users = st.session_state.get(JIRA_USERS_SESSION_KEY)
    cached_source = clean_text(st.session_state.get(JIRA_USERS_SOURCE_KEY))
    cached_signature = clean_text(st.session_state.get(JIRA_USERS_SIGNATURE_KEY))

    # Chỉ đọc bytes khi user thực sự chọn một upload khác.
    if uploaded is not None:
        upload_size = getattr(uploaded, "size", None)
        upload_signature = f"upload::{uploaded.name}::{upload_size}"
        if isinstance(cached_users, list) and cached_users and upload_signature == cached_signature:
            if JIRA_USER_INDEX_SESSION_KEY not in st.session_state:
                st.session_state[JIRA_USER_INDEX_SESSION_KEY] = _build_jira_user_index(cached_users)
            return cached_users, cached_source or uploaded.name

        uploaded_bytes = uploaded.getvalue()
        if uploaded_bytes:
            st.session_state[USER_JIRA_BYTES_KEY] = uploaded_bytes
            st.session_state[USER_JIRA_NAME_KEY] = uploaded.name
            try:
                users = parse_user_jira_bytes(uploaded_bytes)
                if users:
                    return _store_jira_users_in_session(
                        users,
                        source_name=uploaded.name,
                        source_signature=upload_signature,
                    )
            except Exception as exc:
                st.sidebar.warning(f"Không đọc được {uploaded.name}: {exc}")

    # Danh mục đã có trong session => tuyệt đối không đọc file lại mỗi rerun.
    if isinstance(cached_users, list) and cached_users:
        if JIRA_USER_INDEX_SESSION_KEY not in st.session_state:
            st.session_state[JIRA_USER_INDEX_SESSION_KEY] = _build_jira_user_index(cached_users)
        return cached_users, cached_source or "User Jira.xlsx"

    # Lần đầu: ưu tiên tên chuẩn, sau đó tìm User Jira*.xlsx để chịu được hậu tố (1).
    candidate_paths: list[Path] = []
    for filename in USER_JIRA_FILENAMES:
        path = BASE_DIR / filename
        if path.exists():
            candidate_paths.append(path)
    for path in sorted(BASE_DIR.glob("User Jira*.xlsx")):
        if path not in candidate_paths:
            candidate_paths.append(path)

    errors: list[str] = []
    for path in candidate_paths:
        try:
            users = load_jira_users(str(path.resolve()))
            if users:
                return _store_jira_users_in_session(
                    users,
                    source_name=path.name,
                    source_signature=f"path::{path.resolve()}",
                )
            errors.append(f"{path.name}: không có user active hợp lệ")
        except Exception as exc:
            errors.append(f"{path.name}: {exc}")

    # Session cũ có bytes upload nhưng chưa có danh mục parsed (ví dụ app vừa nâng version).
    stored_bytes = st.session_state.get(USER_JIRA_BYTES_KEY)
    stored_name = clean_text(st.session_state.get(USER_JIRA_NAME_KEY))
    if isinstance(stored_bytes, bytes) and stored_bytes:
        try:
            users = parse_user_jira_bytes(stored_bytes)
            if users:
                return _store_jira_users_in_session(
                    users,
                    source_name=stored_name or "User Jira.xlsx",
                    source_signature=f"stored::{len(stored_bytes)}::{stored_name}",
                )
        except Exception as exc:
            errors.append(f"{stored_name or 'User Jira.xlsx'}: {exc}")

    if errors:
        st.sidebar.warning(
            "Không load được danh mục User Jira; Reporter/Assignee sẽ dùng lazy nhập tay. "
            + " | ".join(errors[:2])
        )
    else:
        st.sidebar.warning(
            "Không tìm thấy User Jira.xlsx cạnh app.py. Reporter/Assignee dùng lazy nhập tay."
        )
    st.session_state[JIRA_USERS_SESSION_KEY] = []
    st.session_state[JIRA_USER_INDEX_SESSION_KEY] = _build_jira_user_index([])
    return [], ""


# ============================================================
# LỊCH ÂM VIỆT NAM + NGÀY NGHỈ
# Thuật toán thiên văn thuần Python (múi giờ Việt Nam UTC+7),
# phù hợp cho dải năm sử dụng của app, đặc biệt 2024-2032.
# ============================================================

VIETNAM_TIME_ZONE = 7.0
VIETNAM_CULTURE_DAY_START_YEAR = 2026


def _jd_from_date(day: int, month: int, year: int) -> int:
    a = (14 - month) // 12
    y = year + 4800 - a
    m = month + 12 * a - 3
    jd = day + (153 * m + 2) // 5 + 365 * y + y // 4 - y // 100 + y // 400 - 32045
    if jd < 2299161:
        jd = day + (153 * m + 2) // 5 + 365 * y + y // 4 - 32083
    return jd


def _jd_to_date(jd: int) -> tuple[int, int, int]:
    if jd > 2299160:
        a = jd + 32044
        b = (4 * a + 3) // 146097
        c = a - (b * 146097) // 4
    else:
        b = 0
        c = jd + 32082
    d = (4 * c + 3) // 1461
    e = c - (1461 * d) // 4
    m = (5 * e + 2) // 153
    day = e - (153 * m + 2) // 5 + 1
    month = m + 3 - 12 * (m // 10)
    year = b * 100 + d - 4800 + m // 10
    return int(day), int(month), int(year)


def _new_moon(k: int) -> float:
    t = k / 1236.85
    t2 = t * t
    t3 = t2 * t
    dr = math.pi / 180.0
    jd1 = (
        2415020.75933
        + 29.53058868 * k
        + 0.0001178 * t2
        - 0.000000155 * t3
    )
    jd1 += 0.00033 * math.sin((166.56 + 132.87 * t - 0.009173 * t2) * dr)
    m = 359.2242 + 29.10535608 * k - 0.0000333 * t2 - 0.00000347 * t3
    m_pr = 306.0253 + 385.81691806 * k + 0.0107306 * t2 + 0.00001236 * t3
    f = 21.2964 + 390.67050646 * k - 0.0016528 * t2 - 0.00000239 * t3
    c1 = (
        (0.1734 - 0.000393 * t) * math.sin(m * dr)
        + 0.0021 * math.sin(2 * m * dr)
        - 0.4068 * math.sin(m_pr * dr)
        + 0.0161 * math.sin(2 * m_pr * dr)
        - 0.0004 * math.sin(3 * m_pr * dr)
        + 0.0104 * math.sin(2 * f * dr)
        - 0.0051 * math.sin((m + m_pr) * dr)
        - 0.0074 * math.sin((m - m_pr) * dr)
        + 0.0004 * math.sin((2 * f + m) * dr)
        - 0.0004 * math.sin((2 * f - m) * dr)
        - 0.0006 * math.sin((2 * f + m_pr) * dr)
        + 0.0010 * math.sin((2 * f - m_pr) * dr)
        + 0.0005 * math.sin((2 * m_pr + m) * dr)
    )
    if t < -11:
        delta_t = (
            0.001
            + 0.000839 * t
            + 0.0002261 * t2
            - 0.00000845 * t3
            - 0.000000081 * t * t3
        )
    else:
        delta_t = -0.000278 + 0.000265 * t + 0.000262 * t2
    return jd1 + c1 - delta_t


def _sun_longitude(jdn: float) -> float:
    t = (jdn - 2451545.0) / 36525.0
    t2 = t * t
    dr = math.pi / 180.0
    m = 357.52910 + 35999.05030 * t - 0.0001559 * t2 - 0.00000048 * t * t2
    l0 = 280.46645 + 36000.76983 * t + 0.0003032 * t2
    dl = (
        (1.914600 - 0.004817 * t - 0.000014 * t2) * math.sin(dr * m)
        + (0.019993 - 0.000101 * t) * math.sin(2 * dr * m)
        + 0.000290 * math.sin(3 * dr * m)
    )
    longitude = (l0 + dl) * dr
    return longitude - math.pi * 2 * math.floor(longitude / (math.pi * 2))


def _get_new_moon_day(k: int, time_zone: float = VIETNAM_TIME_ZONE) -> int:
    return int(_new_moon(k) + 0.5 + time_zone / 24.0)


def _get_sun_longitude(day_number: int, time_zone: float = VIETNAM_TIME_ZONE) -> int:
    return int(_sun_longitude(day_number - 0.5 - time_zone / 24.0) / math.pi * 6)


def _get_lunar_month_11(year: int, time_zone: float = VIETNAM_TIME_ZONE) -> int:
    off = _jd_from_date(31, 12, year) - 2415021
    k = int(off / 29.530588853)
    new_moon = _get_new_moon_day(k, time_zone)
    if _get_sun_longitude(new_moon, time_zone) >= 9:
        new_moon = _get_new_moon_day(k - 1, time_zone)
    return new_moon


def _get_leap_month_offset(a11: int, time_zone: float = VIETNAM_TIME_ZONE) -> int:
    k = int(0.5 + (a11 - 2415021.076998695) / 29.530588853)
    last = 0
    i = 1
    arc = _get_sun_longitude(_get_new_moon_day(k + i, time_zone), time_zone)
    while arc != last and i < 14:
        last = arc
        i += 1
        arc = _get_sun_longitude(_get_new_moon_day(k + i, time_zone), time_zone)
    return i - 1


def solar_to_lunar(solar_date: date) -> tuple[int, int, int, int]:
    """Đổi ngày dương -> (ngày, tháng, năm, cờ tháng nhuận) âm lịch Việt Nam."""
    day_number = _jd_from_date(solar_date.day, solar_date.month, solar_date.year)
    k = int((day_number - 2415021.076998695) / 29.530588853)
    month_start = _get_new_moon_day(k + 1)
    if month_start > day_number:
        month_start = _get_new_moon_day(k)

    a11 = _get_lunar_month_11(solar_date.year)
    b11 = a11
    if a11 >= month_start:
        lunar_year = solar_date.year
        a11 = _get_lunar_month_11(solar_date.year - 1)
    else:
        lunar_year = solar_date.year + 1
        b11 = _get_lunar_month_11(solar_date.year + 1)

    lunar_day = day_number - month_start + 1
    diff = int((month_start - a11) / 29)
    lunar_leap = 0
    lunar_month = diff + 11
    if b11 - a11 > 365:
        leap_month_diff = _get_leap_month_offset(a11)
        if diff >= leap_month_diff:
            lunar_month = diff + 10
            if diff == leap_month_diff:
                lunar_leap = 1
    if lunar_month > 12:
        lunar_month -= 12
    if lunar_month >= 11 and diff < 4:
        lunar_year -= 1
    return int(lunar_day), int(lunar_month), int(lunar_year), int(lunar_leap)


def lunar_to_solar(
    lunar_day: int,
    lunar_month: int,
    lunar_year: int,
    lunar_leap: int = 0,
) -> date:
    """Đổi ngày âm Việt Nam -> ngày dương; hỗ trợ cả tháng nhuận."""
    if not 1 <= lunar_month <= 12 or lunar_day < 1:
        raise ValueError("Ngày/tháng âm lịch không hợp lệ.")

    if lunar_month < 11:
        a11 = _get_lunar_month_11(lunar_year - 1)
        b11 = _get_lunar_month_11(lunar_year)
    else:
        a11 = _get_lunar_month_11(lunar_year)
        b11 = _get_lunar_month_11(lunar_year + 1)

    k = int(0.5 + (a11 - 2415021.076998695) / 29.530588853)
    off = lunar_month - 11
    if off < 0:
        off += 12

    if b11 - a11 > 365:
        leap_off = _get_leap_month_offset(a11)
        leap_month = leap_off - 2
        if leap_month < 0:
            leap_month += 12
        if lunar_leap and lunar_month != leap_month:
            raise ValueError("Tháng âm được đánh dấu nhuận nhưng không đúng tháng nhuận của năm.")
        if lunar_leap or off >= leap_off:
            off += 1

    month_start = _get_new_moon_day(k + off)
    day, month, year = _jd_to_date(month_start + lunar_day - 1)
    return date(year, month, day)


def _national_day_adjacent_date(year: int) -> date:
    """Ngày nghỉ liền kề Quốc khánh theo rule cố định của app.

    02/09 luôn nghỉ. Ngày thứ hai được chọn để nối với cuối tuần khi có thể:
    - 02/09 Thứ 2 hoặc Chủ nhật -> chọn 03/09;
    - Thứ 3, Thứ 6 hoặc Thứ 7 -> chọn 01/09;
    - Thứ 5 -> chọn 03/09;
    - Thứ 4 (giữa tuần) -> mặc định 01/09 như yêu cầu.

    Đây là rule lập kế hoạch nội bộ, không cố mô phỏng thông báo nghỉ Quốc khánh
    riêng của từng năm.
    """
    national_day = date(year, 9, 2)
    weekday = national_day.weekday()
    if weekday in {0, 3, 6}:  # Mon, Thu, Sun -> ngày sau giúp nối/giãn lịch tốt hơn.
        return national_day + timedelta(days=1)
    return national_day - timedelta(days=1)


@lru_cache(maxsize=32)
def vietnam_holidays_for_year(year: int) -> frozenset[date]:
    """Tập ngày lễ mà app loại khỏi ngày công cho một năm dương lịch."""
    holidays: set[date] = {
        date(year, 1, 1),
        date(year, 4, 30),
        date(year, 5, 1),
        date(year, 9, 2),
        _national_day_adjacent_date(year),
    }

    # Tết Âm lịch: tối thiểu mùng 1 -> mùng 5 tháng Giêng âm.
    for lunar_day in range(1, 6):
        holidays.add(lunar_to_solar(lunar_day, 1, year))

    # Giỗ Tổ Hùng Vương: 10/3 âm lịch.
    holidays.add(lunar_to_solar(10, 3, year))

    # Nghị quyết 28/2026/QH16 có hiệu lực 01/07/2026; 24/11 áp dụng từ 2026.
    if year >= VIETNAM_CULTURE_DAY_START_YEAR:
        holidays.add(date(year, 11, 24))

    return frozenset(holidays)


def is_vietnam_holiday(d: date) -> bool:
    """True nếu là ngày lễ Việt Nam theo rule lập kế hoạch của app."""
    return d in vietnam_holidays_for_year(d.year)


def is_vietnam_working_day(d: date) -> bool:
    return d.weekday() < 5 and not is_vietnam_holiday(d)


def next_monday_if_weekend(d: date) -> date:
    """Giữ tên hàm cũ để tương thích; nay đẩy qua cả T7/CN và ngày lễ Việt Nam."""
    current = d
    while not is_vietnam_working_day(current):
        current += timedelta(days=1)
    return current


def add_working_days(start: date, n: int) -> date:
    """Cộng N ngày công, tính cả Start sau khi đã đẩy khỏi T7/CN/ngày lễ."""
    try:
        working_days = max(1, int(n))
    except (TypeError, ValueError):
        working_days = 1

    current = next_monday_if_weekend(start)
    remaining = working_days - 1
    while remaining > 0:
        current += timedelta(days=1)
        if is_vietnam_working_day(current):
            remaining -= 1
    return current


def due_date_kh_from_due(due: date) -> date:
    """Due Date KH = Due Date + 2 ngày lịch, rồi đẩy tới ngày làm việc kế tiếp."""
    return next_monday_if_weekend(due + timedelta(days=2))

def safe_file_name(value: str, fallback: str = "jira_import") -> str:
    return slugify(value, fallback)[:120]


def normalize_sheet_key(value: str) -> str:
    # "EV-S0", "EV - S0" và "EV  -  S0" đều về cùng một key.
    return normalize_text(value).upper()


def resolve_sheet_names(workbook_sheetnames: Iterable[str]) -> tuple[list[str], list[str]]:
    actual_map = {normalize_sheet_key(name): name for name in workbook_sheetnames}
    resolved: list[str] = []
    missing: list[str] = []

    for expected in EXPECTED_SHEETS:
        actual = actual_map.get(normalize_sheet_key(expected))
        if actual:
            resolved.append(actual)
        else:
            missing.append(expected)

    expected_keys = {normalize_sheet_key(item) for item in EXPECTED_SHEETS}
    resolved.extend(
        name for name in workbook_sheetnames if normalize_sheet_key(name) not in expected_keys
    )
    return resolved, missing


def canonical_stage_name(actual_sheet_name: str) -> str:
    key = normalize_sheet_key(actual_sheet_name)
    for expected in EXPECTED_SHEETS:
        if normalize_sheet_key(expected) == key:
            return expected
    return clean_text(actual_sheet_name)


def excel_column_to_index(value: str | int) -> int:
    if isinstance(value, int):
        return value
    text = clean_text(value)
    return int(text) if text.isdigit() else column_index_from_string(text.upper())


# ============================================================
# 4. TỰ DÒ HEADER VÀ MAPPING CỘT
# ============================================================


def alias_match_score(field: str, part: str, combined: str) -> int:
    aliases = HEADER_ALIASES[field]
    if part in aliases:
        return 100

    for alias in aliases:
        # Không dùng contains với alias một ký tự để tránh R/A/C/I khớp nhầm.
        if len(alias) >= 4 and (alias in part or alias in combined):
            return max(60, 90 - abs(len(combined) - len(alias)))
    return 0


def detect_field_for_header_parts(parts: list[str]) -> tuple[str | None, int]:
    normalized_parts = [normalize_text(item) for item in parts if normalize_text(item)]
    if not normalized_parts:
        return None, 0

    combined = " ".join(normalized_parts)
    best_field: str | None = None
    best_score = 0

    for role in ("R", "A", "C", "I"):
        for part in normalized_parts:
            if part in HEADER_ALIASES[role]:
                score = 130 if part.lower() == role.lower() else 115
                if score > best_score:
                    best_field, best_score = role, score

        for part in normalized_parts:
            score = alias_match_score(role, part, combined)
            if score > best_score:
                best_field, best_score = role, score

    for field in ("content", "objective", "group", "stt", "raci"):
        for part in normalized_parts:
            score = alias_match_score(field, part, combined)
            if score > best_score:
                best_field, best_score = field, score

    return best_field, best_score


def header_mapping_score(mapping: dict[str, int], confidences: dict[str, int]) -> int:
    weights = {
        "content": 12,
        "objective": 6,
        "group": 3,
        "stt": 4,
        "R": 4,
        "A": 4,
        "C": 4,
        "I": 4,
        "raci": 4,
    }
    return sum(weights.get(field, 1) + confidences.get(field, 0) // 40 for field in mapping)


def find_header_mapping(ws) -> tuple[dict[str, int], int | None, int, str]:
    max_scan_row = min(ws.max_row, 40)
    max_scan_col = min(ws.max_column, 80)
    best: tuple[int, dict[str, int], int, int] | None = None

    for start_row in range(1, max_scan_row + 1):
        for depth in (1, 2, 3):
            if start_row + depth - 1 > max_scan_row:
                continue

            mapping: dict[str, int] = {}
            confidences: dict[str, int] = {}

            for col in range(1, max_scan_col + 1):
                parts = [clean_text(ws.cell(start_row + offset, col).value) for offset in range(depth)]
                field, confidence = detect_field_for_header_parts(parts)
                if not field:
                    continue
                if field not in mapping or confidence > confidences[field]:
                    mapping[field] = col
                    confidences[field] = confidence

            score = header_mapping_score(mapping, confidences)
            supporting_fields = len(set(mapping) - {"content", "raci"})
            if "content" not in mapping or supporting_fields < 1:
                continue

            candidate = (score, mapping, start_row, depth)
            if best is None or candidate[0] > best[0]:
                best = candidate

    if best:
        _, mapping, start_row, depth = best
        return mapping, start_row, depth, "Tự dò tiêu đề"

    return {}, None, 0, "Fallback theo vị trí"


def nonempty_columns(ws, sample_limit: int = 200) -> list[int]:
    result: list[int] = []
    max_row = min(ws.max_row, sample_limit)
    for col in range(1, ws.max_column + 1):
        if any(clean_text(ws.cell(row, col).value) for row in range(1, max_row + 1)):
            result.append(col)
    return result


def fallback_mapping(ws) -> dict[str, int]:
    cols = nonempty_columns(ws)
    if not cols:
        return {}

    if len(cols) >= 8:
        return {
            "group": cols[0],
            "stt": cols[1],
            "content": cols[2],
            "objective": cols[3],
            "R": cols[-4],
            "A": cols[-3],
            "C": cols[-2],
            "I": cols[-1],
        }
    if len(cols) == 7:
        return {
            "stt": cols[0],
            "content": cols[1],
            "objective": cols[2],
            "R": cols[3],
            "A": cols[4],
            "C": cols[5],
            "I": cols[6],
        }
    if len(cols) == 6:
        return {
            "content": cols[0],
            "objective": cols[1],
            "R": cols[2],
            "A": cols[3],
            "C": cols[4],
            "I": cols[5],
        }

    def content_score(col: int) -> tuple[int, int]:
        values = [
            clean_text(ws.cell(row, col).value)
            for row in range(1, min(ws.max_row, 200) + 1)
        ]
        return sum(1 for value in values if len(value) >= 12), sum(map(len, values))

    content_col = max(cols, key=content_score)
    mapping = {"content": content_col}
    preceding = [col for col in cols if col < content_col]
    following = [col for col in cols if col > content_col]

    if preceding:
        mapping["stt"] = preceding[-1]
    if following:
        mapping["objective"] = following[0]
    if len(following) >= 5:
        mapping.update(
            {
                "R": following[-4],
                "A": following[-3],
                "C": following[-2],
                "I": following[-1],
            }
        )
    return mapping


def get_sheet_mapping(ws, canonical_sheet: str) -> tuple[dict[str, int], int, dict[str, Any]]:
    override = SHEET_COLUMN_OVERRIDES.get(canonical_sheet) or SHEET_COLUMN_OVERRIDES.get(ws.title)
    if override:
        mapping = {field: excel_column_to_index(col) for field, col in override.items()}
        return mapping, 1, {
            "method": "Mapping cấu hình thủ công",
            "header_row": None,
            "header_depth": 0,
        }

    mapping, header_row, header_depth, method = find_header_mapping(ws)
    if mapping:
        return mapping, (header_row or 1) + header_depth, {
            "method": method,
            "header_row": header_row,
            "header_depth": header_depth,
        }

    return fallback_mapping(ws), 1, {
        "method": method,
        "header_row": None,
        "header_depth": 0,
    }


# ============================================================
# 5. PARSE WORKBOOK
# ============================================================


def get_cell_text(ws, row: int, mapping: dict[str, int], field: str) -> str:
    col = mapping.get(field)
    return clean_text(ws.cell(row, col).value) if col else ""


def _cell_has_visible_fill(cell) -> bool:
    fill = cell.fill
    if not fill or not fill.fill_type:
        return False

    color = fill.fgColor
    color_type = getattr(color, "type", None)
    color_value = getattr(color, color_type, None) if color_type else None
    if color_type == "rgb":
        color_value = getattr(color, "rgb", None)
    return str(color_value) not in {"None", "00000000", "FFFFFFFF", "00FFFFFF"}


def row_style_flags(ws, row: int, relevant_columns: Iterable[int]) -> dict[str, bool]:
    columns = sorted({col for col in relevant_columns if col})
    cells = [ws.cell(row, col) for col in columns]

    merged_wide = any(
        merged.min_row <= row <= merged.max_row and merged.max_col > merged.min_col
        for merged in ws.merged_cells.ranges
    )
    return {
        "bold": any(bool(cell.font and cell.font.bold) for cell in cells),
        "filled": any(_cell_has_visible_fill(cell) for cell in cells),
        "merged_wide": merged_wide,
    }


def is_probable_header_row(values: Iterable[str]) -> bool:
    detected: set[str] = set()
    for value in values:
        field, confidence = detect_field_for_header_parts([value])
        if field and confidence >= 60:
            detected.add(field)
    return "content" in detected and len(detected) >= 2


def is_numeric_like_stt(value: str) -> bool:
    return bool(value and re.fullmatch(r"\d+(?:[.\-/]\d+)*[a-zA-Z]?", value.strip()))


def looks_like_group_text(value: str) -> bool:
    text = clean_text(value)
    normalized = normalize_text(text)
    if not normalized:
        return False

    if normalized.startswith(
        ("nhom ", "hang muc ", "giai doan ", "phase ", "workstream ", "chu de ", "phan ")
    ):
        return True
    if text.endswith(":") and len(text) <= 160:
        return True
    return len(text) <= 120 and text.upper() == text and any(ch.isalpha() for ch in text)


def is_note_or_total_row(content: str, stt: str, objective: str, raci_values: Iterable[str]) -> bool:
    normalized = normalize_text(content)
    return bool(
        normalized
        and normalized.startswith(("ghi chu", "note", "luu y", "tong", "tong cong", "total"))
        and not stt
        and not objective
        and not any(clean_text(value) for value in raci_values)
    )


def split_inline_content_objective(content: str, objective: str) -> tuple[str, str]:
    content = clean_text(content)
    objective = clean_text(objective)
    if not content or objective:
        return content, objective

    marker_pattern = re.compile(
        r"(?im)^\s*(?:[-*•]\s*)?(?:mục\s*tiêu|mục\s*đích|objective|kết\s*quả\s*mong\s*đợi)\s*[:\-]?\s*"
    )
    match = marker_pattern.search(content)
    if not match:
        return content, objective

    before = content[: match.start()].strip()
    after = content[match.end() :].strip()
    if before and after:
        before = re.sub(
            r"(?im)^\s*(?:[-*•]\s*)?(?:nội\s*dung|tên\s*công\s*việc|content)\s*[:\-]?\s*",
            "",
            before,
        ).strip()
        return before, after
    return content, objective


def parse_combined_raci(value: str) -> dict[str, str]:
    text = clean_text(value)
    result = {"R": "", "A": "", "C": "", "I": ""}
    if not text:
        return result

    prepared = re.sub(r"(?i)(?<!^)(?<!\n)\b([RACI])\s*[:\-]", r"\n\1:", text)
    pattern = re.compile(r"(?ims)^\s*([RACI])\s*[:\-]\s*(.*?)(?=^\s*[RACI]\s*[:\-]|\Z)")
    for role, body in pattern.findall(prepared):
        result[role.upper()] = clean_text(body).strip(";|, ")
    return result


def parse_sheet(ws, canonical_sheet: str) -> tuple[list[FlatTask], dict[str, Any]]:
    mapping, data_start_row, base_diagnostics = get_sheet_mapping(ws, canonical_sheet)
    diagnostics: dict[str, Any] = {
        **base_diagnostics,
        "sheet": canonical_sheet,
        "actual_sheet": ws.title,
        "mapping": {field: get_column_letter(col) for field, col in mapping.items()},
        "task_count": 0,
        "warnings": [],
    }

    if "content" not in mapping:
        diagnostics["warnings"].append("Không xác định được cột nội dung công việc.")
        return [], diagnostics

    relevant_columns = list(mapping.values())
    current_group = canonical_sheet
    parsed_rows: list[dict[str, Any]] = []

    for row in range(data_start_row, ws.max_row + 1):
        if ws.row_dimensions[row].hidden:
            continue

        raw = {
            field: get_cell_text(ws, row, mapping, field)
            for field in ("group", "stt", "content", "objective", "R", "A", "C", "I", "raci")
        }
        if not any(raw.values()) or is_probable_header_row(raw.values()):
            continue

        style = row_style_flags(ws, row, relevant_columns)
        group_value = raw["group"]
        stt = raw["stt"]
        content = raw["content"]
        objective = raw["objective"]
        raci = {role: raw[role] for role in ("R", "A", "C", "I")}

        if raw["raci"] and not any(raci.values()):
            raci = parse_combined_raci(raw["raci"])

        content, objective = split_inline_content_objective(content, objective)

        if group_value:
            current_group = group_value

        if stt and not content and not is_numeric_like_stt(stt):
            current_group = stt
            continue

        if group_value and not content and not objective and not any(raci.values()):
            continue

        if (
            content
            and not stt
            and not objective
            and not any(raci.values())
            and (style["bold"] or style["filled"] or style["merged_wide"] or looks_like_group_text(content))
        ):
            current_group = content
            continue

        if not content and objective and parsed_rows and not stt:
            parsed_rows[-1]["objective"] = smart_join(
                parsed_rows[-1]["objective"], objective, separator="\n"
            )
            continue

        if (
            content
            and not stt
            and not group_value
            and not objective
            and not any(raci.values())
            and parsed_rows
            and re.match(r"^\s*[-*•+]", content)
        ):
            parsed_rows[-1]["objective"] = smart_join(
                parsed_rows[-1]["objective"], content, separator="\n"
            )
            continue

        if not content or is_note_or_total_row(content, stt, objective, raci.values()):
            continue

        parsed_rows.append(
            {
                "sheet": canonical_sheet,
                "source_row": row,
                "group": clean_text(current_group) or canonical_sheet,
                "stt": clean_text(stt),
                "content": clean_text(content),
                "objective": clean_text(objective),
                "R": clean_text(raci["R"]),
                "A": clean_text(raci["A"]),
                "C": clean_text(raci["C"]),
                "I": clean_text(raci["I"]),
            }
        )

    tasks: list[FlatTask] = []
    seen_ids: set[str] = set()
    duplicate_count = 0

    for auto_no, item in enumerate(parsed_rows, start=1):
        item["stt"] = item["stt"] or str(auto_no)
        item["task_id"] = make_task_id(canonical_sheet, item["stt"], item["content"])
        if item["task_id"] in seen_ids:
            duplicate_count += 1
        seen_ids.add(item["task_id"])
        tasks.append(FlatTask(**item))

    diagnostics["task_count"] = len(tasks)
    if not tasks:
        diagnostics["warnings"].append("Sheet không có task hợp lệ sau khi parse.")
    if duplicate_count:
        diagnostics["warnings"].append(
            f"Có {duplicate_count} task trùng Stage + STT + Nội dung; các dòng trùng dùng chung trạng thái tick."
        )
    return tasks, diagnostics


@st.cache_data(show_spinner=False)
def parse_workbook_bytes(file_bytes: bytes) -> dict[str, Any]:
    workbook = load_workbook(BytesIO(file_bytes), data_only=True, read_only=False)
    resolved_sheets, missing_sheets = resolve_sheet_names(workbook.sheetnames)

    tasks_by_stage: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    diagnostics: list[dict[str, Any]] = []

    for actual_sheet in resolved_sheets:
        canonical = canonical_stage_name(actual_sheet)
        tasks, diag = parse_sheet(workbook[actual_sheet], canonical)
        tasks_by_stage[canonical] = [asdict(task) for task in tasks]
        diagnostics.append(diag)

    return {
        "tasks_by_stage": tasks_by_stage,
        "diagnostics": diagnostics,
        "missing_sheets": missing_sheets,
        "workbook_sheets": workbook.sheetnames,
    }


# ============================================================
# 6. TẠO DỮ LIỆU JIRA VÀ FILE EXCEL
# ============================================================


def stage_epic_label(stage: str) -> str:
    return STAGE_EPIC_LABELS.get(stage, f"Giai đoạn {stage}")


def make_epic_name(project_code: str, stage: str) -> str:
    # Giữ signature cũ để không ảnh hưởng nơi gọi khác, nhưng Epic Name theo template
    # chỉ là tên giai đoạn, ví dụ: "Giai đoạn PP".
    return stage_epic_label(stage)[:255]


def make_epic_description(project: ProjectInfo, stage: str) -> str:
    """Epic Description = tên giai đoạn — Tên DA."""
    return f"{stage_epic_label(stage)} — {clean_text(project.project_name)}".strip(" —")


def make_task_description(task: dict[str, Any]) -> str:
    """Description của Task CHỈ lấy cột Mục tiêu; rỗng thì để trống."""
    return clean_text(task.get("objective"))


def first_pic(value: Any, fallback: str = "") -> str:
    """Lấy PIC đầu tiên từ cột R; rỗng thì trả fallback (mặc định là trống)."""
    text = clean_text(value)
    text = re.sub(r"(?i)^\s*(?:R|PIC)\s*[:\-]\s*", "", text)
    if not text:
        return clean_text(fallback)
    first = text.split("/", 1)[0].strip()
    return first or clean_text(fallback)


def empty_jira_row() -> dict[str, Any]:
    """Luôn tạo đúng 17 cột, không thừa/thiếu."""
    return {column: "" for column in JIRA_COLUMNS}


def build_jira_rows(
    *,
    selected_tasks_by_stage: OrderedDict[str, list[dict[str, Any]]],
    project: ProjectInfo,
    priority_by_task_id: dict[str, str],
    story_point_by_task_id: dict[str, int],
    dates_by_task_id: dict[str, dict[str, date]],
    reporter_by_task_id: dict[str, str],
    assignee_by_task_id: dict[str, str],
    title_by_task_id: dict[str, str] | None = None,
) -> list[dict[str, Any]]:
    """Tạo dữ liệu preview/export đúng schema 17 cột của template Jira."""
    rows: list[dict[str, Any]] = []
    pm = clean_text(project.project_manager)

    for stage, stage_tasks in selected_tasks_by_stage.items():
        if not stage_tasks:
            continue

        epic_name = make_epic_name(project.project_code, stage)

        # EPIC
        epic_row = empty_jira_row()
        epic_row.update(
            {
                "Epic Name": epic_name,
                "Tên đầu viêc": epic_name,
                "Description": make_epic_description(project, stage),
                "Loại Issue": "Epic",
                "Mã DA": clean_text(project.project_code),
                "Tên DA": clean_text(project.project_name),
                "Trạng thái": "To Do",
                "Loại DA": clean_text(project.project_category),
                "Project Lead (PM)": pm,
                "Reporter": pm,
                "Assignee": pm,
                "Ưu tiên": "Highest",
                "Epic Link": "",
                "Start Date": format_jira_date(project.start_date),
                "Due Date (KH)": format_jira_date(project.due_date),
                "Due Date": format_jira_date(project.due_date),
                "Story Point": "",
            }
        )
        rows.append(epic_row)

        # TASK
        for task in stage_tasks:
            task_id = clean_text(task.get("task_id"))

            task_priority = priority_by_task_id.get(task_id, DEFAULT_TASK_PRIORITY)
            if task_priority not in PRIORITY_OPTIONS:
                task_priority = DEFAULT_TASK_PRIORITY

            try:
                task_story_point = int(
                    story_point_by_task_id.get(task_id, DEFAULT_STORY_POINT)
                )
            except (TypeError, ValueError):
                task_story_point = DEFAULT_STORY_POINT
            if task_story_point not in STORY_POINT_OPTIONS:
                task_story_point = DEFAULT_STORY_POINT

            task_dates = dates_by_task_id.get(task_id, {})
            task_start = next_monday_if_weekend(_coerce_date(task_dates.get("start"), project.start_date))
            default_due = add_working_days(task_start, DEFAULT_DURATION_DAYS)
            task_due = _coerce_date(task_dates.get("due"), default_due)
            task_due_kh = _coerce_date(
                task_dates.get("due_kh"), due_date_kh_from_due(task_due)
            )

            # Task Reporter chỉ bám Reporter sidebar; không fallback sang PM.
            default_reporter = clean_text(project.reporter)
            task_reporter = clean_text(
                reporter_by_task_id.get(task_id, default_reporter)
            )
            # Task Assignee chỉ lấy từ store đã khởi tạo/gán. Tuyệt đối không
            # fallback sang PM khi preview/export Jira.
            task_assignee = clean_text(assignee_by_task_id.get(task_id, ""))

            task_title = clean_text((title_by_task_id or {}).get(task_id))
            if not task_title:
                task_title = clean_text(task.get("content"))

            task_row = empty_jira_row()
            task_row.update(
                {
                    "Epic Name": "",
                    "Tên đầu viêc": task_title,
                    "Description": make_task_description(task),
                    "Loại Issue": "Task",
                    "Mã DA": clean_text(project.project_code),
                    "Tên DA": clean_text(project.project_name),
                    "Trạng thái": "To Do",
                    "Loại DA": clean_text(project.project_category),
                    "Project Lead (PM)": pm,
                    "Reporter": task_reporter,
                    "Assignee": task_assignee,
                    "Ưu tiên": task_priority,
                    "Epic Link": epic_name,
                    "Start Date": format_jira_date(task_start),
                    "Due Date (KH)": format_jira_date(task_due_kh),
                    "Due Date": format_jira_date(task_due),
                    "Story Point": task_story_point,
                }
            )
            rows.append(task_row)

    return rows



def build_excel_gantt_dataframe(
    *,
    selected_tasks_by_stage: OrderedDict[str, list[dict[str, Any]]],
    project: ProjectInfo,
    story_point_by_task_id: dict[str, int],
    dates_by_task_id: dict[str, dict[str, date]],
    assignee_by_task_id: dict[str, str],
    title_by_task_id: dict[str, str] | None = None,
) -> pd.DataFrame:
    """Nguồn dữ liệu cho sheet Gantt Excel: chỉ Task, không có Epic."""
    rows: list[dict[str, Any]] = []
    for stage, stage_tasks in selected_tasks_by_stage.items():
        for task in stage_tasks:
            task_id = clean_text(task.get("task_id"))
            raw_dates = dates_by_task_id.get(task_id, {})
            task_start = next_monday_if_weekend(_coerce_date(raw_dates.get("start"), project.start_date))
            default_due = add_working_days(task_start, DEFAULT_DURATION_DAYS)
            task_due = _coerce_date(raw_dates.get("due"), default_due)
            task_due_kh = _coerce_date(
                raw_dates.get("due_kh"), due_date_kh_from_due(task_due)
            )
            try:
                sp = int(story_point_by_task_id.get(task_id, DEFAULT_STORY_POINT))
            except (TypeError, ValueError):
                sp = DEFAULT_STORY_POINT
            if sp not in STORY_POINT_OPTIONS:
                sp = DEFAULT_STORY_POINT

            task_title = clean_text((title_by_task_id or {}).get(task_id))
            if not task_title:
                task_title = clean_text(task.get("content"))

            rows.append(
                {
                    "STT": single_line(task.get("stt"), "-"),
                    "Tên task": task_title,
                    "Giai đoạn": stage,
                    "Start Date": task_start,
                    "Due Date": task_due,
                    "Due Date KH": task_due_kh,
                    "SP": sp,
                    # Giữ đúng trạng thái task: chưa gán thì để trống.
                    "Assignee": clean_text(assignee_by_task_id.get(task_id, "")),
                }
            )
    return pd.DataFrame(
        rows,
        columns=[
            "STT",
            "Tên task",
            "Giai đoạn",
            "Start Date",
            "Due Date",
            "Due Date KH",
            "SP",
            "Assignee",
        ],
    )

def build_preview_dataframe(export_df: pd.DataFrame) -> pd.DataFrame:
    """Preview PHẢI giống hệt file xuất: đủ 17 cột, đúng thứ tự, đúng dữ liệu."""
    return export_df.reindex(columns=JIRA_COLUMNS).copy()


EXCEL_DATE_COLUMNS = {"Start Date", "Due Date (KH)", "Due Date"}
EXCEL_DATE_NUMBER_FORMAT = "DD/MMM/YY"


def _parse_excel_date(value: Any) -> date | datetime | None:
    """Chuẩn hóa giá trị ngày trước khi ghi Excel; không trả về text."""
    if value is None:
        return None

    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass

    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return value

    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None

        # Chuỗi preview Jira hiện tại, ví dụ 25/Aug/26.
        jira_match = re.fullmatch(
            r"(\d{1,2})/([A-Za-z]{3})/(\d{2}|\d{4})",
            text,
        )
        if jira_match:
            day_text, month_text, year_text = jira_match.groups()
            month_map = {
                month.lower(): index
                for index, month in enumerate(JIRA_MONTH_ABBR, start=1)
            }
            month = month_map.get(month_text.lower())
            if month is not None:
                year = int(year_text)
                if len(year_text) == 2:
                    year += 2000 if year < 70 else 1900
                return date(year, month, int(day_text))

        # Fallback cho state/data cũ nếu còn ISO hoặc định dạng số phổ biến.
        try:
            return date.fromisoformat(text[:10])
        except ValueError:
            pass

        for pattern in ("%d/%m/%Y", "%Y/%m/%d", "%m/%d/%Y"):
            try:
                return datetime.strptime(text, pattern).date()
            except ValueError:
                continue

        raise ValueError(f"Không parse được ngày Excel: {value!r}")

    raise TypeError(
        f"Giá trị ngày Excel phải là date/datetime/string hợp lệ, nhận {type(value).__name__}"
    )


def write_excel_date(cell: Any, value: date | datetime | str | None) -> None:
    """Ghi ngày dưới dạng Excel serial date thật và áp format hiển thị Jira."""
    parsed = _parse_excel_date(value)
    if parsed is None:
        cell.value = None
        return
    cell.value = parsed
    cell.number_format = EXCEL_DATE_NUMBER_FORMAT


@st.cache_data(show_spinner=False)
def build_excel_bytes(
    dataframe: pd.DataFrame,
    gantt_dataframe: pd.DataFrame | None = None,
) -> bytes:
    """Xuất Jira 17 cột + sheet Gantt có stacked bar liên kết dữ liệu Excel."""
    dataframe = dataframe.reindex(columns=JIRA_COLUMNS).copy()
    gantt_dataframe = (
        gantt_dataframe.copy()
        if isinstance(gantt_dataframe, pd.DataFrame)
        else pd.DataFrame()
    )

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Jira Import"
    worksheet.freeze_panes = "A2"
    worksheet.sheet_view.showGridLines = False

    # Ép Excel tự tính lại công thức helper của Gantt khi user sửa ngày.
    try:
        workbook.calculation.calcMode = "auto"
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
    except Exception:
        pass

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    epic_fill = PatternFill("solid", fgColor="D9EAF7")
    epic_font = Font(bold=True)
    top_alignment = Alignment(vertical="top")
    wrap_alignment = Alignment(vertical="top", wrap_text=True)

    for col_idx, column_name in enumerate(JIRA_COLUMNS, start=1):
        cell = worksheet.cell(row=1, column=col_idx, value=column_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
    worksheet.row_dimensions[1].height = 34

    issue_type_index = JIRA_COLUMNS.index("Loại Issue")
    wrap_columns = {"Tên đầu viêc", "Description"}

    for row_idx, values in enumerate(
        dataframe.itertuples(index=False, name=None), start=2
    ):
        issue_type = _excel_value(values[issue_type_index])
        for col_idx, raw_value in enumerate(values, start=1):
            value = _excel_value(raw_value)
            column_name = JIRA_COLUMNS[col_idx - 1]
            cell = worksheet.cell(row=row_idx, column=col_idx)

            if column_name in EXCEL_DATE_COLUMNS:
                # Jira Import bắt buộc là Excel date thật, không phải text dd/mmm/yy.
                # Helper chấp nhận cả date/datetime và chuỗi preview cũ rồi chuẩn hóa về ngày.
                write_excel_date(cell, value)
            else:
                cell.value = value
                # Ép chuỗi bắt đầu bằng '=' thành text, tránh Excel hiểu là công thức.
                if isinstance(value, str) and value.startswith("="):
                    cell.data_type = "s"

            cell.alignment = (
                wrap_alignment if column_name in wrap_columns else top_alignment
            )
            if issue_type == "Epic":
                cell.fill = epic_fill
                cell.font = epic_font

        worksheet.row_dimensions[row_idx].height = 30 if issue_type == "Epic" else 42

    max_row = max(1, len(dataframe) + 1)
    worksheet.auto_filter.ref = (
        f"A1:{get_column_letter(len(JIRA_COLUMNS))}{max_row}"
    )

    width_map = {
        "Epic Name": 28,
        "Tên đầu viêc": 56,
        "Description": 62,
        "Loại Issue": 12,
        "Mã DA": 15,
        "Tên DA": 28,
        "Trạng thái": 14,
        "Loại DA": 18,
        "Project Lead (PM)": 22,
        "Reporter": 22,
        "Assignee": 22,
        "Ưu tiên": 12,
        "Epic Link": 28,
        "Start Date": 14,
        "Due Date (KH)": 16,
        "Due Date": 14,
        "Story Point": 12,
    }
    for col_idx, column_name in enumerate(JIRA_COLUMNS, start=1):
        worksheet.column_dimensions[get_column_letter(col_idx)].width = width_map.get(
            column_name, 18
        )

    # -------------------- Sheet 2: Gantt --------------------
    gantt_ws = workbook.create_sheet("Gantt")
    gantt_ws.sheet_view.showGridLines = False
    gantt_ws.freeze_panes = "A4"

    instruction = (
        "Gantt liên kết trực tiếp với bảng bên dưới. Hãy sửa Start Date / Due Date "
        "trong các cột D/E; Excel sẽ tính lại Days from min start + Duration và chart cập nhật. "
        "Nếu thêm task mới, copy công thức cột I/J xuống dòng mới và dùng Select Data để kéo dài "
        "range chart đến dòng vừa thêm."
    )
    gantt_ws["A1"] = instruction
    gantt_ws["A1"].font = Font(bold=True, color="1F4E78")
    gantt_ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
    gantt_ws["A1"].comment = Comment(
        "Chart dùng vùng cố định từ dòng dữ liệu hiện có. Khi thêm dòng mới thủ công trong Excel, "
        "hãy copy công thức I/J và mở Select Data để mở rộng vùng series/category.",
        "OpenAI",
    )
    gantt_ws.merge_cells("A1:J1")
    gantt_ws.row_dimensions[1].height = 46

    source_headers = [
        "STT",
        "Tên task",
        "Giai đoạn",
        "Start Date",
        "Due Date",
        "Due Date KH",
        "SP",
        "Assignee",
        "Days from min start",
        "Duration",
    ]
    header_row = 3
    data_start_row = 4
    for col_idx, column_name in enumerate(source_headers, start=1):
        cell = gantt_ws.cell(row=header_row, column=col_idx, value=column_name)
        cell.fill = PatternFill("solid", fgColor="00AEEF")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    gantt_ws.row_dimensions[header_row].height = 32

    gantt_ws["K1"] = "Min Start (helper)"
    gantt_ws["K1"].font = Font(bold=True)

    if not gantt_dataframe.empty:
        last_data_row = data_start_row + len(gantt_dataframe) - 1
        gantt_ws["K2"] = f"=MIN(D{data_start_row}:D{last_data_row})"
        gantt_ws["K2"].number_format = EXCEL_DATE_NUMBER_FORMAT

        for excel_row, values in enumerate(
            gantt_dataframe[
                [
                    "STT",
                    "Tên task",
                    "Giai đoạn",
                    "Start Date",
                    "Due Date",
                    "Due Date KH",
                    "SP",
                    "Assignee",
                ]
            ].itertuples(index=False, name=None),
            start=data_start_row,
        ):
            for col_idx, raw_value in enumerate(values, start=1):
                value = _excel_value(raw_value)
                cell = gantt_ws.cell(row=excel_row, column=col_idx)
                if col_idx in {4, 5, 6}:
                    # Gantt cũng giữ date serial thật để công thức/chart làm việc ổn định.
                    write_excel_date(cell, value)
                else:
                    cell.value = value
                cell.alignment = wrap_alignment if col_idx in {2, 8} else top_alignment

            # Công thức helper liên kết với Start/Due. Excel tự recalc khi user sửa D/E.
            gantt_ws.cell(
                row=excel_row,
                column=9,
                value=f"=D{excel_row}-$K$2",
            )
            gantt_ws.cell(
                row=excel_row,
                column=10,
                value=f"=MAX(1,E{excel_row}-D{excel_row}+1)",
            )
            gantt_ws.row_dimensions[excel_row].height = 24

        gantt_ws.auto_filter.ref = f"A{header_row}:J{last_data_row}"

        # Stacked Bar chuẩn Gantt: series 1 = offset ẩn, series 2 = duration.
        chart = BarChart()
        chart.type = "bar"
        chart.grouping = "stacked"
        chart.overlap = 100
        chart.style = 10
        chart.title = "Gantt tiến độ task"
        chart.y_axis.title = "Tên task"
        chart.x_axis.title = "Số ngày từ mốc Start sớm nhất"
        chart.height = max(7.5, min(18.0, 0.38 * len(gantt_dataframe) + 5.0))
        chart.width = 28
        chart.legend = None
        chart.gapWidth = 45

        data_ref = Reference(
            gantt_ws,
            min_col=9,
            max_col=10,
            min_row=header_row,
            max_row=last_data_row,
        )
        category_ref = Reference(
            gantt_ws,
            min_col=2,
            min_row=data_start_row,
            max_row=last_data_row,
        )
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(category_ref)

        if chart.series:
            # Offset chỉ dùng để đẩy thanh duration sang đúng Start Date -> phải ẩn.
            chart.series[0].graphicalProperties.noFill = True
            chart.series[0].graphicalProperties.line.noFill = True
        if len(chart.series) > 1:
            chart.series[1].graphicalProperties.solidFill = "00AEEF"
            chart.series[1].graphicalProperties.line.solidFill = "0095D0"

        try:
            chart.y_axis.scaling.orientation = "maxMin"
        except Exception:
            pass
        gantt_ws.add_chart(chart, "M3")
    else:
        gantt_ws["A4"] = "Không có Task trong phạm vi xuất."

    gantt_widths = {
        "A": 9,
        "B": 52,
        "C": 16,
        "D": 14,
        "E": 14,
        "F": 14,
        "G": 8,
        "H": 22,
        "I": 20,
        "J": 12,
        "K": 18,
    }
    for col_letter, width in gantt_widths.items():
        gantt_ws.column_dimensions[col_letter].width = width

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()

def _excel_value(value: Any) -> Any:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return value




# ============================================================
# 7. SESSION STATE: FILE, TASK VÀ EXPANDER
# ============================================================


def selection_store_key(file_token: str) -> str:
    return f"selected_ids::{file_token}"


def task_widget_key(file_token: str, task: dict[str, Any]) -> str:
    # source_row chỉ phân biệt widget; trạng thái nghiệp vụ vẫn theo task_id.
    raw = f"{task.get('task_id', '')}||{task.get('source_row', '')}".encode(
        "utf-8", errors="ignore"
    )
    return f"task_checkbox::{file_token}::{hashlib.sha1(raw).hexdigest()[:20]}"


def get_selected_ids(file_token: str) -> set[str]:
    value = st.session_state.get(selection_store_key(file_token), set())
    if isinstance(value, set):
        return set(value)
    if isinstance(value, (list, tuple)):
        return set(value)
    return set()


def initialize_selection(
    file_token: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
) -> None:
    valid_ids = {
        clean_text(task.get("task_id"))
        for tasks in tasks_by_stage.values()
        for task in tasks
        if clean_text(task.get("task_id"))
    }
    selected = get_selected_ids(file_token).intersection(valid_ids)
    st.session_state[selection_store_key(file_token)] = selected


def priority_store_key(file_token: str) -> str:
    return f"task_priority::{file_token}"


def story_point_store_key(file_token: str) -> str:
    return f"task_story_point::{file_token}"


def duration_store_key(file_token: str) -> str:
    return f"task_duration_days::{file_token}"


def dates_store_key(file_token: str) -> str:
    return f"dates::{file_token}"


def reporter_store_key(file_token: str) -> str:
    return f"task_reporter::{file_token}"


def assignee_store_key(file_token: str) -> str:
    return f"task_assignee::{file_token}"


def title_store_key(file_token: str) -> str:
    return f"task_title::{file_token}"


def title_draft_widget_key(file_token: str, task: dict[str, Any]) -> str:
    return task_setting_widget_key(file_token, task, "title_draft_widget")


def get_title_store(file_token: str) -> dict[str, str]:
    return get_text_store(file_token, title_store_key(file_token))


def task_title_value(file_token: str, task: dict[str, Any]) -> str:
    task_id = clean_text(task.get("task_id"))
    original = clean_text(task.get("content")) or "(Không có nội dung)"
    edited = clean_text(get_title_store(file_token).get(task_id))
    return edited or original


def save_task_title(
    file_token: str,
    task_id: str,
    original_title: str,
    draft_key: str,
) -> None:
    value = clean_text(st.session_state.get(draft_key))
    fallback = clean_text(original_title) or "(Không có nội dung)"
    if not value:
        value = fallback
    store = get_title_store(file_token)
    # Nếu user sửa lại đúng nội dung gốc thì bỏ override để store gọn hơn.
    if value == fallback:
        store.pop(task_id, None)
    else:
        store[task_id] = value
    st.session_state[title_store_key(file_token)] = store
    st.session_state[draft_key] = value


def cancel_task_title(
    file_token: str,
    task_id: str,
    original_title: str,
    draft_key: str,
) -> None:
    current = clean_text(get_title_store(file_token).get(task_id))
    st.session_state[draft_key] = current or clean_text(original_title) or "(Không có nội dung)"


def touched_store_key(file_token: str) -> str:
    # Theo dõi field đã sửa riêng để đổi sidebar không làm mất chỉnh tay.
    return f"task_touched_fields::{file_token}"


def manual_dates_store_key(file_token: str) -> str:
    """Task đã sửa lịch thủ công sẽ được khóa khỏi auto-chain."""
    return f"manual_dates::{file_token}"


def chain_suggest_toggle_key(file_token: str, stage: str) -> str:
    return f"chain_suggest::{file_token}::{slugify(stage)}"


def chain_shift_toggle_key(file_token: str, stage: str) -> str:
    return f"chain_shift_following::{file_token}::{slugify(stage)}"


def get_manual_dates_store(file_token: str) -> dict[str, bool]:
    raw = st.session_state.get(manual_dates_store_key(file_token), {})
    if not isinstance(raw, dict):
        return {}
    return {str(task_id): bool(value) for task_id, value in raw.items() if bool(value)}


def save_manual_dates_store(file_token: str, store: dict[str, bool]) -> None:
    st.session_state[manual_dates_store_key(file_token)] = {
        str(task_id): True for task_id, value in store.items() if bool(value)
    }


def is_task_manual_dates(file_token: str, task_id: str) -> bool:
    return bool(get_manual_dates_store(file_token).get(task_id, False))


def set_task_manual_dates(
    file_token: str,
    task_id: str,
    manual: bool = True,
) -> None:
    store = get_manual_dates_store(file_token)
    if manual:
        store[task_id] = True
    else:
        store.pop(task_id, None)
    save_manual_dates_store(file_token, store)


def chain_suggest_enabled(file_token: str, stage: str) -> bool:
    return bool(st.session_state.get(chain_suggest_toggle_key(file_token, stage), True))


def chain_shift_enabled(file_token: str, stage: str) -> bool:
    return bool(st.session_state.get(chain_shift_toggle_key(file_token, stage), False))


def project_defaults_signature_key(file_token: str) -> str:
    return f"project_defaults_signature::{file_token}"


def get_priority_store(file_token: str) -> dict[str, str]:
    value = st.session_state.get(priority_store_key(file_token), {})
    return dict(value) if isinstance(value, dict) else {}


def get_story_point_store(file_token: str) -> dict[str, int]:
    value = st.session_state.get(story_point_store_key(file_token), {})
    if not isinstance(value, dict):
        return {}

    result: dict[str, int] = {}
    for task_id, raw_value in value.items():
        try:
            parsed = int(raw_value)
        except (TypeError, ValueError):
            parsed = DEFAULT_STORY_POINT
        result[str(task_id)] = (
            parsed if parsed in STORY_POINT_OPTIONS else DEFAULT_STORY_POINT
        )
    return result


def get_duration_store(file_token: str) -> dict[str, int]:
    value = st.session_state.get(duration_store_key(file_token), {})
    if not isinstance(value, dict):
        return {}
    result: dict[str, int] = {}
    for task_id, raw_value in value.items():
        try:
            parsed = max(1, int(raw_value))
        except (TypeError, ValueError):
            parsed = DEFAULT_DURATION_DAYS
        result[str(task_id)] = parsed
    return result


def get_text_store(file_token: str, store_key: str) -> dict[str, str]:
    value = st.session_state.get(store_key, {})
    if not isinstance(value, dict):
        return {}
    return {str(task_id): clean_text(text) for task_id, text in value.items()}


def get_reporter_store(file_token: str) -> dict[str, str]:
    return get_text_store(file_token, reporter_store_key(file_token))


def get_assignee_store(file_token: str) -> dict[str, str]:
    return get_text_store(file_token, assignee_store_key(file_token))


def _coerce_date(value: Any, fallback: date) -> date:
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        try:
            return date.fromisoformat(value[:10])
        except ValueError:
            pass
    return fallback


def get_dates_store(file_token: str) -> dict[str, dict[str, date]]:
    raw_store = st.session_state.get(dates_store_key(file_token), {})
    if not isinstance(raw_store, dict):
        return {}

    result: dict[str, dict[str, date]] = {}
    for task_id, raw_dates in raw_store.items():
        if not isinstance(raw_dates, dict):
            continue
        parsed: dict[str, date] = {}
        for field in ("start", "due_kh", "due"):
            value = raw_dates.get(field)
            if isinstance(value, date):
                parsed[field] = value
            elif isinstance(value, str):
                try:
                    parsed[field] = date.fromisoformat(value[:10])
                except ValueError:
                    pass
        result[str(task_id)] = parsed
    return result


def get_touched_store(file_token: str) -> dict[str, set[str]]:
    raw = st.session_state.get(touched_store_key(file_token), {})
    if not isinstance(raw, dict):
        return {}
    result: dict[str, set[str]] = {}
    for task_id, fields in raw.items():
        if isinstance(fields, (set, list, tuple)):
            result[str(task_id)] = {str(field) for field in fields}
    return result


def save_touched_store(file_token: str, store: dict[str, set[str]]) -> None:
    st.session_state[touched_store_key(file_token)] = {
        task_id: sorted(fields) for task_id, fields in store.items()
    }


def mark_task_touched(file_token: str, task_id: str, *fields: str) -> None:
    touched = get_touched_store(file_token)
    touched.setdefault(task_id, set()).update(fields)
    save_touched_store(file_token, touched)


def initialize_task_settings(
    file_token: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    project: ProjectInfo,
    jira_users: list[dict[str, str]] | None = None,
) -> None:
    all_tasks = [task for tasks in tasks_by_stage.values() for task in tasks]
    valid_ids = {
        clean_text(task.get("task_id"))
        for task in all_tasks
        if clean_text(task.get("task_id"))
    }

    priority_store = {
        task_id: value
        for task_id, value in get_priority_store(file_token).items()
        if task_id in valid_ids and value in PRIORITY_OPTIONS
    }
    story_store = {
        task_id: value
        for task_id, value in get_story_point_store(file_token).items()
        if task_id in valid_ids and value in STORY_POINT_OPTIONS
    }
    duration_store = {
        task_id: max(1, int(value))
        for task_id, value in get_duration_store(file_token).items()
        if task_id in valid_ids
    }
    dates_store = {
        task_id: values
        for task_id, values in get_dates_store(file_token).items()
        if task_id in valid_ids
    }
    reporter_store = {
        task_id: value
        for task_id, value in get_reporter_store(file_token).items()
        if task_id in valid_ids
    }
    assignee_store = {
        task_id: value
        for task_id, value in get_assignee_store(file_token).items()
        if task_id in valid_ids
    }
    title_store = {
        task_id: value
        for task_id, value in get_title_store(file_token).items()
        if task_id in valid_ids and clean_text(value)
    }
    touched_store = {
        task_id: fields
        for task_id, fields in get_touched_store(file_token).items()
        if task_id in valid_ids
    }
    manual_dates_store = {
        task_id: True
        for task_id, value in get_manual_dates_store(file_token).items()
        if task_id in valid_ids and value
    }

    new_signature = (
        project.start_date.isoformat(),
        clean_text(project.reporter),
        clean_text(project.project_manager),
    )
    old_signature = st.session_state.get(project_defaults_signature_key(file_token))
    project_start_changed = bool(
        old_signature
        and isinstance(old_signature, (list, tuple))
        and len(old_signature) >= 1
        and old_signature[0] != new_signature[0]
    )

    # Task Reporter có thể bám Reporter sidebar; nếu sidebar trống thì để trống.
    # Không dùng PM làm fallback cho Task Reporter.
    default_reporter = clean_text(project.reporter)

    for task in all_tasks:
        task_id = clean_text(task.get("task_id"))
        if not task_id:
            continue

        priority_store.setdefault(task_id, DEFAULT_TASK_PRIORITY)
        story_store.setdefault(task_id, DEFAULT_STORY_POINT)
        duration = max(1, int(duration_store.get(task_id, DEFAULT_DURATION_DAYS)))
        duration_store[task_id] = duration

        touched = touched_store.get(task_id, set())
        manual_dates = bool(manual_dates_store.get(task_id, False))
        existing_dates = dict(dates_store.get(task_id, {}))

        if not existing_dates:
            task_start = next_monday_if_weekend(project.start_date)
            task_due = add_working_days(task_start, duration)
            dates_store[task_id] = {
                "start": task_start,
                "due": task_due,
                "due_kh": due_date_kh_from_due(task_due),
            }
        else:
            task_start = next_monday_if_weekend(
                _coerce_date(existing_dates.get("start"), project.start_date)
            )

            # Start chưa sửa riêng thì tiếp tục bám Start Date dự án.
            # Chỉ khi Start dự án thật sự đổi mới tính lại Due/Due KH,
            # nhờ vậy chỉnh tay Due/Due KH không bị mất sau các rerun thông thường.
            if project_start_changed and "start" not in touched and not manual_dates:
                task_start = next_monday_if_weekend(project.start_date)
                task_due = add_working_days(task_start, duration)
                dates_store[task_id] = {
                    "start": task_start,
                    "due": task_due,
                    "due_kh": due_date_kh_from_due(task_due),
                }
            else:
                task_due_default = add_working_days(task_start, duration)
                task_due = _coerce_date(existing_dates.get("due"), task_due_default)
                task_due_kh = _coerce_date(
                    existing_dates.get("due_kh"), due_date_kh_from_due(task_due)
                )
                dates_store[task_id] = {
                    "start": task_start,
                    "due": task_due,
                    "due_kh": task_due_kh,
                }

        if "reporter" not in touched:
            reporter_store[task_id] = default_reporter
        else:
            reporter_store.setdefault(task_id, default_reporter)

        # Task Assignee KHÔNG lấy PM làm mặc định.
        # PIC cột R (nếu có) chỉ dùng làm giá trị khởi tạo cho task chưa từng sửa.
        default_assignee = first_pic(task.get("R"), "")
        if jira_users and default_assignee:
            default_assignee = resolve_jira_username(
                default_assignee, jira_users, fallback=""
            )
        if "assignee" not in touched:
            assignee_store[task_id] = default_assignee
        else:
            assignee_store.setdefault(task_id, "")

    if jira_users:
        project_reporter_username = resolve_jira_username(
            project.reporter, jira_users, fallback=""
        )
        for task in all_tasks:
            task_id = clean_text(task.get("task_id"))
            if not task_id:
                continue
            reporter_store[task_id] = resolve_jira_username(
                reporter_store.get(task_id),
                jira_users,
                fallback=project_reporter_username,
            )
            assignee_store[task_id] = resolve_jira_username(
                assignee_store.get(task_id),
                jira_users,
                fallback="",
            )

    st.session_state[priority_store_key(file_token)] = priority_store
    st.session_state[story_point_store_key(file_token)] = story_store
    st.session_state[duration_store_key(file_token)] = duration_store
    st.session_state[dates_store_key(file_token)] = dates_store
    st.session_state[reporter_store_key(file_token)] = reporter_store
    st.session_state[assignee_store_key(file_token)] = assignee_store
    st.session_state[title_store_key(file_token)] = title_store
    save_touched_store(file_token, touched_store)
    save_manual_dates_store(file_token, manual_dates_store)
    st.session_state[project_defaults_signature_key(file_token)] = new_signature


def task_setting_widget_key(
    file_token: str,
    task: dict[str, Any],
    setting_name: str,
) -> str:
    raw = (
        f"{task.get('task_id', '')}||{task.get('source_row', '')}||{setting_name}"
    ).encode("utf-8", errors="ignore")
    digest = hashlib.sha1(raw).hexdigest()[:20]
    return f"{setting_name}::{file_token}::{digest}"


def task_priority_value(file_token: str, task_id: str) -> str:
    value = get_priority_store(file_token).get(task_id, DEFAULT_TASK_PRIORITY)
    return value if value in PRIORITY_OPTIONS else DEFAULT_TASK_PRIORITY


def task_story_point_value(file_token: str, task_id: str) -> int:
    value = int(get_story_point_store(file_token).get(task_id, DEFAULT_STORY_POINT))
    return value if value in STORY_POINT_OPTIONS else DEFAULT_STORY_POINT


def task_duration_value(file_token: str, task_id: str) -> int:
    try:
        return max(
            1,
            int(
                get_duration_store(file_token).get(
                    task_id, DEFAULT_DURATION_DAYS
                )
            ),
        )
    except (TypeError, ValueError):
        return DEFAULT_DURATION_DAYS


def task_reporter_value(
    file_token: str, task_id: str, project: ProjectInfo
) -> str:
    fallback = clean_text(project.reporter)
    return clean_text(get_reporter_store(file_token).get(task_id, fallback))


def task_assignee_value(
    file_token: str,
    task_id: str,
    task: dict[str, Any],
    project: ProjectInfo,
) -> str:
    # Store đã được initialize từ PIC cột R (nếu có). Nếu chưa có giá trị thì trống.
    # Không fallback sang PM ở bước render/Gantt.
    return clean_text(get_assignee_store(file_token).get(task_id, ""))


def task_dates_value(
    file_token: str,
    task_id: str,
    project: ProjectInfo,
) -> dict[str, date]:
    store = get_dates_store(file_token)
    raw = store.get(task_id, {})
    duration = task_duration_value(file_token, task_id)
    task_start = next_monday_if_weekend(
        _coerce_date(raw.get("start"), project.start_date)
    )
    default_due = add_working_days(task_start, duration)
    task_due = _coerce_date(raw.get("due"), default_due)
    task_due_kh = _coerce_date(raw.get("due_kh"), due_date_kh_from_due(task_due))
    return {"start": task_start, "due_kh": task_due_kh, "due": task_due}


def sync_task_priority(file_token: str, task_id: str, widget_key: str) -> None:
    store = get_priority_store(file_token)
    value = clean_text(st.session_state.get(widget_key))
    store[task_id] = value if value in PRIORITY_OPTIONS else DEFAULT_TASK_PRIORITY
    st.session_state[priority_store_key(file_token)] = store


def sync_task_story_point(file_token: str, task_id: str, widget_key: str) -> None:
    store = get_story_point_store(file_token)
    try:
        value = int(st.session_state.get(widget_key, DEFAULT_STORY_POINT))
    except (TypeError, ValueError):
        value = DEFAULT_STORY_POINT
    store[task_id] = value if value in STORY_POINT_OPTIONS else DEFAULT_STORY_POINT
    st.session_state[story_point_store_key(file_token)] = store


def _recalculate_task_dates(
    file_token: str,
    task_id: str,
    *,
    start_value: date | None = None,
    duration_value: int | None = None,
) -> dict[str, date]:
    dates_store = get_dates_store(file_token)
    duration_store = get_duration_store(file_token)
    current = dict(dates_store.get(task_id, {}))

    task_start = next_monday_if_weekend(
        start_value or _coerce_date(current.get("start"), date.today())
    )
    duration = duration_value or max(
        1, int(duration_store.get(task_id, DEFAULT_DURATION_DAYS))
    )
    task_due = add_working_days(task_start, duration)
    task_due_kh = due_date_kh_from_due(task_due)

    duration_store[task_id] = duration
    dates_store[task_id] = {
        "start": task_start,
        "due": task_due,
        "due_kh": task_due_kh,
    }
    st.session_state[duration_store_key(file_token)] = duration_store
    st.session_state[dates_store_key(file_token)] = dates_store
    return dates_store[task_id]


def _sync_task_date_widgets(
    file_token: str,
    task: dict[str, Any],
    calculated: dict[str, date],
    *,
    duration: int | None = None,
) -> None:
    """Đồng bộ widget nếu task đã từng được render; store vẫn là nguồn dữ liệu chính."""
    values: dict[str, Any] = {
        "start_date_widget": calculated["start"],
        "due_kh_date_widget": calculated["due_kh"],
        "due_date_widget": calculated["due"],
    }
    if duration is not None:
        values["duration_widget"] = duration

    for setting_name, value in values.items():
        widget_key = task_setting_widget_key(file_token, task, setting_name)
        if widget_key in st.session_state:
            st.session_state[widget_key] = value


def _task_by_id(
    stage_tasks: list[dict[str, Any]],
    task_id: str,
) -> dict[str, Any] | None:
    for task in stage_tasks:
        if clean_text(task.get("task_id")) == task_id:
            return task
    return None


def _ordered_stage_names(
    tasks_by_stage: dict[str, list[dict[str, Any]]],
) -> list[str]:
    """Thứ tự chuỗi: EXPECTED_SHEETS trước, sheet ngoài chuẩn giữ thứ tự workbook."""
    available = list(tasks_by_stage.keys())
    expected_order = [stage for stage in EXPECTED_SHEETS if stage in tasks_by_stage]
    extras = [stage for stage in available if stage not in EXPECTED_SHEETS]
    return [*expected_order, *extras]


def _iter_selected_tasks_global(
    *,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    selected_ids: set[str],
) -> Iterable[tuple[str, dict[str, Any]]]:
    """Duyệt task đã tick theo thứ tự giai đoạn rồi thứ tự task trong từng stage."""
    for stage in _ordered_stage_names(tasks_by_stage):
        for task in tasks_by_stage.get(stage, []):
            task_id = clean_text(task.get("task_id"))
            if task_id and task_id in selected_ids:
                yield stage, task


def _previous_selected_task_global(
    *,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    task_id: str,
    selected_ids: set[str],
) -> tuple[str, dict[str, Any]] | None:
    """Task tick gần nhất đứng trước task_id trong chuỗi toàn cục."""
    previous: tuple[str, dict[str, Any]] | None = None
    for stage in _ordered_stage_names(tasks_by_stage):
        for task in tasks_by_stage.get(stage, []):
            current_id = clean_text(task.get("task_id"))
            if current_id == task_id:
                return previous
            if current_id and current_id in selected_ids:
                previous = (stage, task)
    return None


def next_working_day_after(d: date) -> date:
    """Ngày làm việc kế tiếp *sau* d, bỏ T7/CN và ngày lễ Việt Nam."""
    return next_monday_if_weekend(d + timedelta(days=1))


def _chain_start_from_previous(
    *,
    previous_due: date | None,
    previous_stage: str | None,
    current_stage: str,
    project: ProjectInfo,
) -> date:
    """Trong stage: Start = Due trước; sang stage: Start = ngày công kế tiếp."""
    if previous_due is None or previous_stage is None:
        return project.start_date
    if previous_stage == current_stage:
        return previous_due
    return next_working_day_after(previous_due)


def suggest_task_dates_from_chain(
    *,
    file_token: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    stage: str,
    task_id: str,
    project: ProjectInfo,
    selected_ids: set[str] | None = None,
    force: bool = False,
) -> bool:
    """Gợi ý task vừa tick theo chuỗi toàn cục; task manual không bị ghi đè."""
    if not task_id:
        return False
    if is_task_manual_dates(file_token, task_id) and not force:
        return False

    selected = set(selected_ids) if selected_ids is not None else get_selected_ids(file_token)
    if task_id not in selected:
        return False

    task = _task_by_id(tasks_by_stage.get(stage, []), task_id)
    if task is None:
        return False

    previous = _previous_selected_task_global(
        tasks_by_stage=tasks_by_stage,
        task_id=task_id,
        selected_ids=selected,
    )
    if previous is None:
        suggested_start = project.start_date
    else:
        previous_stage, previous_task = previous
        previous_id = clean_text(previous_task.get("task_id"))
        previous_due = task_dates_value(file_token, previous_id, project)["due"]
        suggested_start = _chain_start_from_previous(
            previous_due=previous_due,
            previous_stage=previous_stage,
            current_stage=stage,
            project=project,
        )

    duration = task_duration_value(file_token, task_id)
    calculated = _recalculate_task_dates(
        file_token,
        task_id,
        start_value=suggested_start,
        duration_value=duration,
    )
    _sync_task_date_widgets(
        file_token,
        task,
        calculated,
        duration=duration,
    )
    return True


def _rebuild_auto_chain_for_stage(
    *,
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    project: ProjectInfo,
) -> int:
    """Dựng lại các task auto của stage; task manual giữ nguyên và làm mốc khóa."""
    selected = get_selected_ids(file_token)
    updated = 0
    for task in tasks_by_stage.get(stage, []):
        task_id = clean_text(task.get("task_id"))
        if not task_id or task_id not in selected or is_task_manual_dates(file_token, task_id):
            continue
        if suggest_task_dates_from_chain(
            file_token=file_token,
            tasks_by_stage=tasks_by_stage,
            stage=stage,
            task_id=task_id,
            project=project,
            selected_ids=selected,
        ):
            updated += 1
    return updated


def handle_chain_suggest_toggle(
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    project: ProjectInfo,
) -> None:
    """Khi bật gợi ý, cập nhật ngay chuỗi stage hiện tại và mốc nối stage trước."""
    if not chain_suggest_enabled(file_token, stage):
        return
    updated = _rebuild_auto_chain_for_stage(
        file_token=file_token,
        stage=stage,
        tasks_by_stage=tasks_by_stage,
        project=project,
    )
    if updated:
        st.session_state[bulk_feedback_key(file_token, stage)] = (
            f"Đã cập nhật gợi ý chuỗi cho {updated} task auto trong {stage}, "
            "bao gồm mốc nối từ giai đoạn trước."
        )
        request_gantt_refresh(file_token)


def shift_following_selected_tasks(
    *,
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    anchor_task_id: str,
    project: ProjectInfo,
) -> int:
    """Dịch task tick phía sau trên chuỗi toàn cục; task manual là mốc khóa."""
    if not chain_shift_enabled(file_token, stage):
        return 0

    selected = get_selected_ids(file_token)
    if anchor_task_id not in selected:
        return 0

    anchor_seen = False
    previous_due = task_dates_value(file_token, anchor_task_id, project)["due"]
    previous_stage = stage
    updated = 0

    for current_stage, task in _iter_selected_tasks_global(
        tasks_by_stage=tasks_by_stage,
        selected_ids=selected,
    ):
        task_id = clean_text(task.get("task_id"))
        if not anchor_seen:
            if task_id == anchor_task_id:
                anchor_seen = True
            continue

        if is_task_manual_dates(file_token, task_id):
            previous_due = task_dates_value(file_token, task_id, project)["due"]
            previous_stage = current_stage
            continue

        duration = task_duration_value(file_token, task_id)
        start_value = _chain_start_from_previous(
            previous_due=previous_due,
            previous_stage=previous_stage,
            current_stage=current_stage,
            project=project,
        )
        calculated = _recalculate_task_dates(
            file_token,
            task_id,
            start_value=start_value,
            duration_value=duration,
        )
        _sync_task_date_widgets(
            file_token,
            task,
            calculated,
            duration=duration,
        )
        previous_due = calculated["due"]
        previous_stage = current_stage
        updated += 1

    return updated


def apply_sequential_chain_to_all_selected(
    file_token: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    feedback_stage: str,
    project: ProjectInfo,
) -> None:
    """Force dựng lại chuỗi toàn cục theo stage/task, giữ duration từng task."""
    selected = get_selected_ids(file_token)
    chosen = list(
        _iter_selected_tasks_global(
            tasks_by_stage=tasks_by_stage,
            selected_ids=selected,
        )
    )
    if not chosen:
        st.session_state[bulk_feedback_key(file_token, feedback_stage)] = (
            "Chưa có task nào được tick."
        )
        return

    previous_due: date | None = None
    previous_stage: str | None = None
    updated = 0

    for current_stage, task in chosen:
        task_id = clean_text(task.get("task_id"))
        if not task_id:
            continue

        duration = task_duration_value(file_token, task_id)
        start_value = _chain_start_from_previous(
            previous_due=previous_due,
            previous_stage=previous_stage,
            current_stage=current_stage,
            project=project,
        )
        calculated = _recalculate_task_dates(
            file_token,
            task_id,
            start_value=start_value,
            duration_value=duration,
        )
        _sync_task_date_widgets(
            file_token,
            task,
            calculated,
            duration=duration,
        )

        # Giữ hành vi cũ của nút Apply: user chủ động đưa task về auto-chain.
        set_task_manual_dates(file_token, task_id, False)
        previous_due = calculated["due"]
        previous_stage = current_stage
        updated += 1

    st.session_state[bulk_feedback_key(file_token, feedback_stage)] = (
        f"Đã áp dụng chuỗi tuần tự toàn cục cho {updated} task đã tick. "
        "Trong cùng giai đoạn: Start = Due task trước; sang giai đoạn: "
        "Start = ngày làm việc kế tiếp sau Due cuối giai đoạn trước."
    )
    if updated:
        request_gantt_refresh(file_token)


def sync_task_start_and_recalculate(
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    task_id: str,
    start_widget_key: str,
    due_kh_widget_key: str,
    due_widget_key: str,
    project: ProjectInfo,
) -> None:
    start_value = st.session_state.get(start_widget_key)
    if not isinstance(start_value, date):
        return

    calculated = _recalculate_task_dates(
        file_token, task_id, start_value=start_value
    )
    mark_task_touched(file_token, task_id, "start")
    set_task_manual_dates(file_token, task_id, True)

    if start_widget_key in st.session_state:
        st.session_state[start_widget_key] = calculated["start"]
    if due_kh_widget_key in st.session_state:
        st.session_state[due_kh_widget_key] = calculated["due_kh"]
    if due_widget_key in st.session_state:
        st.session_state[due_widget_key] = calculated["due"]

    shift_following_selected_tasks(
        file_token=file_token,
        stage=stage,
        tasks_by_stage=tasks_by_stage,
        anchor_task_id=task_id,
        project=project,
    )
    request_gantt_refresh(file_token)


def sync_task_duration_and_recalculate(
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    task_id: str,
    duration_widget_key: str,
    start_widget_key: str,
    due_kh_widget_key: str,
    due_widget_key: str,
    project: ProjectInfo,
) -> None:
    try:
        duration = max(1, int(st.session_state.get(duration_widget_key, DEFAULT_DURATION_DAYS)))
    except (TypeError, ValueError):
        duration = DEFAULT_DURATION_DAYS

    current_dates = get_dates_store(file_token).get(task_id, {})
    start_value = st.session_state.get(start_widget_key)
    if not isinstance(start_value, date):
        start_value = _coerce_date(current_dates.get("start"), project.start_date)

    calculated = _recalculate_task_dates(
        file_token,
        task_id,
        start_value=start_value,
        duration_value=duration,
    )
    mark_task_touched(file_token, task_id, "duration")
    set_task_manual_dates(file_token, task_id, True)

    if start_widget_key in st.session_state:
        st.session_state[start_widget_key] = calculated["start"]
    if due_kh_widget_key in st.session_state:
        st.session_state[due_kh_widget_key] = calculated["due_kh"]
    if due_widget_key in st.session_state:
        st.session_state[due_widget_key] = calculated["due"]

    shift_following_selected_tasks(
        file_token=file_token,
        stage=stage,
        tasks_by_stage=tasks_by_stage,
        anchor_task_id=task_id,
        project=project,
    )
    request_gantt_refresh(file_token)


def sync_task_manual_date(
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    task_id: str,
    field: str,
    widget_key: str,
    project: ProjectInfo,
) -> None:
    if field not in {"due_kh", "due"}:
        return
    value = st.session_state.get(widget_key)
    if not isinstance(value, date):
        return

    store = get_dates_store(file_token)
    task_dates = dict(store.get(task_id, {}))
    task_dates[field] = value
    store[task_id] = task_dates
    st.session_state[dates_store_key(file_token)] = store

    mark_task_touched(file_token, task_id, field)
    set_task_manual_dates(file_token, task_id, True)

    # Due Date ảnh hưởng toàn bộ chuỗi phía sau; Due Date KH không đổi chuỗi.
    if field == "due":
        shift_following_selected_tasks(
            file_token=file_token,
            stage=stage,
            tasks_by_stage=tasks_by_stage,
            anchor_task_id=task_id,
            project=project,
        )
    request_gantt_refresh(file_token)

def sync_task_text(
    file_token: str,
    task_id: str,
    field: str,
    widget_key: str,
) -> None:
    value = clean_text(st.session_state.get(widget_key))
    if field == "reporter":
        store = get_reporter_store(file_token)
        store[task_id] = value
        st.session_state[reporter_store_key(file_token)] = store
        mark_task_touched(file_token, task_id, "reporter")
    elif field == "assignee":
        store = get_assignee_store(file_token)
        store[task_id] = value
        st.session_state[assignee_store_key(file_token)] = store
        mark_task_touched(file_token, task_id, "assignee")


def active_lazy_user_editor_key(file_token: str) -> str:
    return f"active_lazy_user_editor::{file_token}"


def _set_lazy_user_editor(
    file_token: str,
    edit_key: str,
    is_open: bool,
    parent_stage: str = "",
    parent_group_name: str = "",
) -> None:
    """Chỉ mount 1 picker và giữ group cha mở khi bấm Đổi/Hủy."""
    if parent_stage and parent_group_name:
        set_expander_open_state(file_token, parent_stage, parent_group_name, True)

    active_key = active_lazy_user_editor_key(file_token)
    if is_open:
        st.session_state[active_key] = edit_key
    elif st.session_state.get(active_key) == edit_key:
        st.session_state.pop(active_key, None)


def _commit_lazy_user_selection(
    file_token: str,
    task_id: str,
    field: str,
    widget_key: str,
    edit_key: str,
    parent_stage: str = "",
    parent_group_name: str = "",
) -> None:
    sync_task_text(file_token, task_id, field, widget_key)
    _set_lazy_user_editor(
        file_token,
        edit_key,
        False,
        parent_stage,
        parent_group_name,
    )


def render_lazy_user_field(
    container: Any,
    *,
    label: str,
    file_token: str,
    task: dict[str, Any],
    task_id: str,
    field: str,
    current_value: str,
    jira_users: list[dict[str, str]] | None,
    parent_stage: str = "",
    parent_group_name: str = "",
) -> None:
    """Per-task people UI nhẹ: mặc định chỉ text + nút Đổi; picker chỉ mount khi mở."""
    edit_key = task_setting_widget_key(file_token, task, f"{field}_editor_open")
    picker_key = task_setting_widget_key(file_token, task, f"{field}_picker")
    open_key = task_setting_widget_key(file_token, task, f"{field}_change_button")
    cancel_key = task_setting_widget_key(file_token, task, f"{field}_cancel_button")

    editing = st.session_state.get(active_lazy_user_editor_key(file_token)) == edit_key
    if not editing:
        container.caption(label)
        value_col, change_col = container.columns([3.5, 1.0], gap="small")
        display_value = jira_user_short_display(current_value, jira_users)
        value_col.write(display_value)
        change_col.button(
            "Đổi",
            key=open_key,
            on_click=_set_lazy_user_editor,
            args=(
                file_token,
                edit_key,
                True,
                parent_stage,
                parent_group_name,
            ),
            help=f"Đổi {label} cho riêng task này",
            use_container_width=True,
        )
        return

    if jira_users:
        options = jira_user_options(jira_users)
        desired = resolve_jira_username(current_value, jira_users)
        if desired not in options:
            desired = ""
        if picker_key not in st.session_state or st.session_state.get(picker_key) != desired:
            st.session_state[picker_key] = desired

        display_map = _get_jira_user_index(jira_users)["display_by_username"]
        container.selectbox(
            label,
            options,
            key=picker_key,
            format_func=lambda username: display_map.get(username, username),
            on_change=_commit_lazy_user_selection,
            args=(
                file_token,
                task_id,
                field,
                picker_key,
                edit_key,
                parent_stage,
                parent_group_name,
            ),
            help="Chọn xong app tự lưu username và đóng picker.",
        )
    else:
        if picker_key not in st.session_state:
            st.session_state[picker_key] = clean_text(current_value)
        container.text_input(
            label,
            key=picker_key,
            on_change=_commit_lazy_user_selection,
            args=(
                file_token,
                task_id,
                field,
                picker_key,
                edit_key,
                parent_stage,
                parent_group_name,
            ),
            placeholder="Nhập Jira username rồi Enter",
        )

    container.button(
        "Hủy",
        key=cancel_key,
        on_click=_set_lazy_user_editor,
        args=(
            file_token,
            edit_key,
            False,
            parent_stage,
            parent_group_name,
        ),
        use_container_width=False,
    )


def bulk_feedback_key(file_token: str, stage: str) -> str:
    return f"bulk_feedback::{file_token}::{slugify(stage)}"


def assign_story_point_to_selected_stage(
    file_token: str,
    stage: str,
    stage_tasks: list[dict[str, Any]],
    bulk_widget_key: str,
) -> None:
    selected = get_selected_ids(file_token)
    try:
        story_point = int(st.session_state.get(bulk_widget_key, DEFAULT_STORY_POINT))
    except (TypeError, ValueError):
        story_point = DEFAULT_STORY_POINT
    if story_point not in STORY_POINT_OPTIONS:
        story_point = DEFAULT_STORY_POINT

    store = get_story_point_store(file_token)
    updated = 0
    for task in stage_tasks:
        task_id = clean_text(task.get("task_id"))
        if task_id not in selected:
            continue
        store[task_id] = story_point
        updated += 1
        widget_key = task_setting_widget_key(
            file_token, task, "story_point_widget"
        )
        if widget_key in st.session_state:
            st.session_state[widget_key] = story_point

    st.session_state[story_point_store_key(file_token)] = store
    st.session_state[bulk_feedback_key(file_token, stage)] = (
        f"Đã gán SP = {story_point} cho {updated} task."
        if updated
        else "Chưa có task nào được tick trong giai đoạn này."
    )


def assign_priority_to_selected_stage(
    file_token: str,
    stage: str,
    stage_tasks: list[dict[str, Any]],
    bulk_widget_key: str,
) -> None:
    selected = get_selected_ids(file_token)
    priority = clean_text(st.session_state.get(bulk_widget_key))
    if priority not in PRIORITY_OPTIONS:
        priority = DEFAULT_TASK_PRIORITY

    store = get_priority_store(file_token)
    updated = 0
    for task in stage_tasks:
        task_id = clean_text(task.get("task_id"))
        if task_id not in selected:
            continue
        store[task_id] = priority
        updated += 1
        widget_key = task_setting_widget_key(file_token, task, "priority_widget")
        if widget_key in st.session_state:
            st.session_state[widget_key] = priority

    st.session_state[priority_store_key(file_token)] = store
    st.session_state[bulk_feedback_key(file_token, stage)] = (
        f"Đã gán Priority = {priority} cho {updated} task."
        if updated
        else "Chưa có task nào được tick trong giai đoạn này."
    )


def assign_people_to_selected_stage(
    file_token: str,
    stage: str,
    stage_tasks: list[dict[str, Any]],
    reporter_key: str,
    assignee_key: str,
) -> None:
    selected = get_selected_ids(file_token)
    reporter = clean_text(st.session_state.get(reporter_key))
    assignee = clean_text(st.session_state.get(assignee_key))

    reporter_store = get_reporter_store(file_token)
    assignee_store = get_assignee_store(file_token)
    updated = 0

    for task in stage_tasks:
        task_id = clean_text(task.get("task_id"))
        if task_id not in selected:
            continue
        reporter_store[task_id] = reporter
        assignee_store[task_id] = assignee
        mark_task_touched(file_token, task_id, "reporter", "assignee")
        updated += 1

        for setting_name, value in (
            ("reporter_widget", reporter),
            ("assignee_widget", assignee),
        ):
            widget_key = task_setting_widget_key(file_token, task, setting_name)
            if widget_key in st.session_state:
                st.session_state[widget_key] = value

    st.session_state[reporter_store_key(file_token)] = reporter_store
    st.session_state[assignee_store_key(file_token)] = assignee_store
    st.session_state[bulk_feedback_key(file_token, stage)] = (
        f"Đã gán Reporter/Assignee cho {updated} task."
        if updated
        else "Chưa có task nào được tick trong giai đoạn này."
    )


def sync_task_selection(
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    task_id: str,
    widget_key: str,
    project: ProjectInfo,
) -> None:
    """Tick ON nhận gợi ý chuỗi toàn cục; tick OFF chỉ rời chuỗi, không xóa dates."""
    selected = get_selected_ids(file_token)
    was_selected = task_id in selected
    checked = bool(st.session_state.get(widget_key, False))

    selection_changed = checked != was_selected
    if checked:
        selected.add(task_id)
    else:
        selected.discard(task_id)
    st.session_state[selection_store_key(file_token)] = selected

    newly_selected = checked and not was_selected
    if (
        newly_selected
        and chain_suggest_enabled(file_token, stage)
        and not is_task_manual_dates(file_token, task_id)
    ):
        changed = suggest_task_dates_from_chain(
            file_token=file_token,
            tasks_by_stage=tasks_by_stage,
            stage=stage,
            task_id=task_id,
            project=project,
            selected_ids=selected,
        )
        if changed and chain_shift_enabled(file_token, stage):
            shift_following_selected_tasks(
                file_token=file_token,
                stage=stage,
                tasks_by_stage=tasks_by_stage,
                anchor_task_id=task_id,
                project=project,
            )

    if selection_changed:
        request_gantt_refresh(file_token)


def set_stage_selection(
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    selected_value: bool,
    project: ProjectInfo,
) -> None:
    """Chọn/bỏ chọn stage; chọn tất cả cập nhật chuỗi stage theo mốc toàn cục."""
    stage_tasks = tasks_by_stage.get(stage, [])
    selected = get_selected_ids(file_token)
    selected_before = set(selected)
    chain_updated = 0

    if selected_value:
        for task in stage_tasks:
            task_id = clean_text(task.get("task_id"))
            if task_id:
                selected.add(task_id)
        st.session_state[selection_store_key(file_token)] = selected

        if chain_suggest_enabled(file_token, stage):
            chain_updated = _rebuild_auto_chain_for_stage(
                file_token=file_token,
                stage=stage,
                tasks_by_stage=tasks_by_stage,
                project=project,
            )
    else:
        stage_ids = {
            clean_text(task.get("task_id")) for task in stage_tasks
        }
        selected.difference_update(stage_ids)
        st.session_state[selection_store_key(file_token)] = selected

    for task in stage_tasks:
        widget_key = task_widget_key(file_token, task)
        if widget_key in st.session_state:
            st.session_state[widget_key] = selected_value

    if selected != selected_before or chain_updated:
        request_gantt_refresh(file_token)

def selected_tasks_for_stage(
    file_token: str,
    tasks: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    selected = get_selected_ids(file_token)
    return [
        task
        for task in tasks
        if clean_text(task.get("task_id")) in selected
    ]


def collect_selected_tasks_for_export(
    *,
    file_token: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    selected_stage: str,
    export_scope: str,
) -> OrderedDict[str, list[dict[str, Any]]]:
    result: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    stages = (
        [selected_stage]
        if export_scope == EXPORT_SCOPE_CURRENT
        else list(tasks_by_stage)
    )

    for stage in stages:
        chosen = selected_tasks_for_stage(
            file_token, tasks_by_stage.get(stage, [])
        )
        if chosen:
            result[stage] = chosen
    return result


def expander_store_key(file_token: str) -> str:
    return f"expander_open_store::{file_token}"


def expander_group_id(stage: str, group_name: str) -> str:
    return f"{clean_text(stage)}||{clean_text(group_name)}"


def expander_widget_key(file_token: str, stage: str, group_name: str) -> str:
    raw = expander_group_id(stage, group_name).encode("utf-8", errors="ignore")
    group_hash = hashlib.sha1(raw).hexdigest()[:16]
    return f"exp_{file_token}_{slugify(stage)}_{group_hash}"


def get_expander_store(file_token: str) -> dict[str, bool]:
    value = st.session_state.get(expander_store_key(file_token), {})
    return dict(value) if isinstance(value, dict) else {}


def expander_state_key(file_token: str, stage: str, group_name: str) -> str:
    """Key state riêng, ổn định theo file + stage + group; không phụ thuộc rerun."""
    raw = expander_group_id(stage, group_name).encode("utf-8", errors="ignore")
    group_hash = hashlib.sha1(raw).hexdigest()[:16]
    return f"expander_open::{file_token}::{slugify(stage)}::{group_hash}"


def set_expander_open_state(
    file_token: str,
    stage: str,
    group_name: str,
    is_open: bool,
) -> None:
    """Ghi state vào key riêng và mirror store cũ để tương thích session hiện tại."""
    value = bool(is_open)
    state_key = expander_state_key(file_token, stage, group_name)
    st.session_state[state_key] = value

    group_id = expander_group_id(stage, group_name)
    store = get_expander_store(file_token)
    store[group_id] = value
    st.session_state[expander_store_key(file_token)] = store


def get_expander_open_state(
    file_token: str,
    stage: str,
    group_name: str,
    default_open: bool,
) -> bool:
    """Đọc state đã lưu; default_open chỉ được dùng đúng lần khởi tạo đầu tiên."""
    state_key = expander_state_key(file_token, stage, group_name)
    if state_key in st.session_state:
        return bool(st.session_state[state_key])

    # Tương thích session tạo bởi bản app trước: ưu tiên store cũ nếu đã có state.
    group_id = expander_group_id(stage, group_name)
    legacy_store = get_expander_store(file_token)
    initial = bool(legacy_store[group_id]) if group_id in legacy_store else bool(default_open)
    set_expander_open_state(file_token, stage, group_name, initial)
    return initial


def sync_expander_state(
    file_token: str,
    stage: str,
    group_name: str,
    widget_key: str,
) -> None:
    """Callback duy nhất ghi trạng thái mở/đóng từ widget về session store."""
    current = bool(st.session_state.get(widget_key, False))
    set_expander_open_state(file_token, stage, group_name, current)


def render_stateful_expander(
    *,
    file_token: str,
    stage: str,
    group_name: str,
    label: str,
    default_open: bool,
    force_open: bool,
    body: Callable[[], None],
) -> None:
    """Render group với state mở/đóng bền vững qua fragment/full rerun.

    Session state theo ``file_token + stage + group_name`` là nguồn sự thật duy nhất.
    ``default_open`` chỉ seed lần đầu; mọi rerun sau luôn restore state đã lưu.
    """
    widget_key = expander_widget_key(file_token, stage, group_name)
    desired_open = get_expander_open_state(
        file_token, stage, group_name, default_open
    )

    if force_open and not desired_open:
        set_expander_open_state(file_token, stage, group_name, True)
        desired_open = True

    # Đồng bộ widget state TRƯỚC khi widget được mount. Điều này đặc biệt quan trọng
    # sau callback Đổi user / chọn user / full rerun do tick hoặc sửa ngày.
    if st.session_state.get(widget_key) != desired_open:
        st.session_state[widget_key] = desired_open

    if KEYED_EXPANDER_SUPPORTED:
        # Luôn truyền expanded từ state đã lưu, không chỉ lần đầu. Nếu Streamlit rerun
        # fragment/full-app, expander sẽ được restore đúng trạng thái trước interaction.
        with st.expander(
            label,
            expanded=desired_open,
            key=widget_key,
            on_change=sync_expander_state,
            args=(file_token, stage, group_name, widget_key),
        ):
            body()
        return

    # Streamlit cũ không cho key/on_change trên st.expander: dùng toggle làm header
    # nhưng vẫn dùng cùng state_key, nên tick/Đổi/chọn user/sửa field không làm ẩn group.
    toggle = getattr(st, "toggle", st.checkbox)
    is_open = toggle(
        label,
        key=widget_key,
        on_change=sync_expander_state,
        args=(file_token, stage, group_name, widget_key),
    )
    if is_open:
        with st.container(border=True):
            body()


# ============================================================
# 8. UI HELPERS + GANTT
# ============================================================


def inject_custom_css() -> None:
    """Accent Karofi pastel đậm hơn + layout compact + sidebar rộng."""
    st.markdown(
        """
        <style>
        :root {
            --karofi-cyan: #00AEEF;
            --karofi-cyan-hover: #0095D0;
            --karofi-highlight: #B8E6F8;
            --karofi-highlight-mid: #7DD3F0;
            --karofi-weekend: #E8EEF2;
            --karofi-border: #D9E1E5;
            --karofi-separator: #E7ECEF;
            --karofi-text: #1A1A1A;
        }

        /* ===== Layout rộng nhưng compact ===== */
        .block-container {
            max-width: 100%;
            width: 100%;
            padding-top: 0.8rem;
            padding-left: 1.15rem;
            padding-right: 1.15rem;
            padding-bottom: 2rem;
        }

        /*
        Workflow Bước 1-4 luôn giữ cùng một bề rộng, kể cả khi bật Gantt wide.
        Streamlit thêm class st-key-<key> cho container có key, nên chỉ các
        container workflow/toolbar bị giới hạn; Gantt chính vẫn độc lập.
        */
        [class*="st-key-karofi-workflow-centered-"],
        [class*="st-key-karofi-workflow-toolbar-"] {
            width: min(100%, 1200px) !important;
            max-width: 1200px !important;
            margin-left: auto !important;
            margin-right: auto !important;
            box-sizing: border-box;
        }
        [class*="st-key-karofi-gantt-main-"] {
            width: 100% !important;
            max-width: none !important;
            margin-left: 0 !important;
            margin-right: 0 !important;
            box-sizing: border-box;
        }
        /* ===== Brand header: chừa vùng an toàn dưới Streamlit toolbar ===== */
        [data-testid="stMainBlockContainer"] {
            padding-top: 4.5rem !important;
            overflow: visible !important;
        }
        .karofi-brand-header {
            display: flex;
            align-items: center;
            gap: 18px;
            min-height: 72px;
            width: 100%;
            margin: 0 0 0.55rem 0;
            padding: 0.4rem 0.35rem 0.5rem 0.35rem;
            box-sizing: border-box;
            position: relative;
            z-index: 1100;
            overflow: visible;
            background: #FFFFFF;
        }
        .karofi-brand-logo {
            flex: 0 0 auto;
            min-width: 150px;
            height: 52px;
            display: flex;
            align-items: center;
            justify-content: flex-start;
            overflow: visible;
        }
        .karofi-brand-logo img {
            display: block;
            width: auto;
            height: 52px;
            max-width: 190px;
            max-height: 52px;
            object-fit: contain;
            object-position: left center;
        }
        .karofi-brand-logo-fallback {
            font-size: 1.35rem;
            font-weight: 800;
            color: #00AEEF;
            letter-spacing: 0.03em;
        }
        .karofi-brand-copy {
            min-width: 0;
            flex: 1 1 auto;
            overflow: visible;
        }
        .karofi-brand-title {
            margin: 0;
            color: var(--karofi-text);
            font-size: clamp(1.35rem, 2vw, 1.85rem);
            line-height: 1.16;
            font-weight: 750;
            white-space: normal;
            overflow-wrap: anywhere;
        }
        .karofi-brand-subtitle {
            margin-top: 0.22rem;
            color: rgba(49, 51, 63, 0.72);
            font-size: 0.88rem;
            line-height: 1.3;
        }
        @media (max-width: 760px) {
            [data-testid="stMainBlockContainer"] {
                padding-top: 4.1rem !important;
            }
            .karofi-brand-header {
                gap: 12px;
                min-height: 66px;
                align-items: flex-start;
            }
            .karofi-brand-logo {
                min-width: 112px;
                height: 44px;
            }
            .karofi-brand-logo img {
                height: 44px;
                max-height: 44px;
                max-width: 145px;
            }
        }

        section[data-testid="stSidebar"] {
            min-width: 32vw !important;
            width: 34vw !important;
            max-width: 36vw !important;
            border-right: 1px solid var(--karofi-border);
        }
        section[data-testid="stSidebar"] > div {
            min-width: 32vw !important;
            width: 34vw !important;
            max-width: 36vw !important;
        }
        @media (max-width: 1100px) {
            section[data-testid="stSidebar"],
            section[data-testid="stSidebar"] > div {
                min-width: 420px !important;
                width: 420px !important;
                max-width: 420px !important;
            }
        }
        [data-testid="stSidebar"] .block-container {
            padding-top: 0.65rem;
            padding-left: 0.9rem;
            padding-right: 0.9rem;
            padding-bottom: 1.2rem;
        }
        [data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
            gap: 0.45rem;
        }
        [data-testid="stMainBlockContainer"] [data-testid="stVerticalBlock"] {
            gap: 0.55rem;
        }
        [data-testid="stHorizontalBlock"] {
            gap: 0.45rem;
        }

        /* ===== Button ===== */
        div[data-testid="stButton"] > button,
        div[data-testid="stDownloadButton"] > button,
        button[data-testid="stBaseButton-primary"],
        button[data-testid="stBaseButton-secondary"] {
            min-height: 2.25rem;
            background: var(--karofi-cyan) !important;
            border: 1px solid var(--karofi-cyan) !important;
            color: #FFFFFF !important;
            border-radius: 0.5rem !important;
            transition: background-color 0.15s ease, border-color 0.15s ease,
                        box-shadow 0.15s ease, transform 0.15s ease;
        }
        div[data-testid="stButton"] > button *,
        div[data-testid="stDownloadButton"] > button *,
        button[data-testid="stBaseButton-primary"] *,
        button[data-testid="stBaseButton-secondary"] * {
            color: #FFFFFF !important;
        }
        div[data-testid="stButton"] > button:not(:disabled):hover,
        div[data-testid="stDownloadButton"] > button:not(:disabled):hover,
        button[data-testid="stBaseButton-primary"]:not(:disabled):hover,
        button[data-testid="stBaseButton-secondary"]:not(:disabled):hover {
            background: var(--karofi-cyan-hover) !important;
            border-color: var(--karofi-cyan-hover) !important;
            box-shadow: 0 2px 8px rgba(0, 149, 208, 0.20);
        }
        div[data-testid="stButton"] > button:focus-visible,
        div[data-testid="stDownloadButton"] > button:focus-visible,
        button[data-testid="stBaseButton-primary"]:focus-visible,
        button[data-testid="stBaseButton-secondary"]:focus-visible {
            outline: none !important;
            box-shadow: 0 0 0 2px var(--karofi-cyan) !important;
        }
        div[data-testid="stButton"] > button:disabled,
        button[data-testid="stBaseButton-primary"]:disabled,
        button[data-testid="stBaseButton-secondary"]:disabled {
            opacity: 0.52;
            cursor: not-allowed;
        }
        div[data-testid="stDownloadButton"] > button {
            width: 100%;
            min-height: 2.75rem;
            font-weight: 750 !important;
            box-shadow: 0 3px 12px rgba(0, 174, 239, 0.22);
        }

        /* Nút popover bút: nhỏ, không chiếm chiều cao task. */
        [data-testid="stPopover"] button {
            min-height: 1.65rem !important;
            height: 1.65rem !important;
            min-width: 1.8rem !important;
            padding: 0.05rem 0.35rem !important;
            background: transparent !important;
            border: 1px solid var(--karofi-highlight-mid) !important;
            color: var(--karofi-cyan-hover) !important;
            box-shadow: none !important;
        }
        [data-testid="stPopover"] button * {
            color: var(--karofi-cyan-hover) !important;
        }
        [data-testid="stPopover"] button:hover {
            background: var(--karofi-highlight) !important;
        }

        /* ===== Input / select / date / textarea ===== */
        div[data-baseweb="input"],
        div[data-baseweb="select"] > div,
        [data-testid="stTextArea"] textarea {
            border-color: var(--karofi-border) !important;
            border-radius: 0.45rem !important;
            box-shadow: none !important;
            transition: border-color 0.14s ease, box-shadow 0.14s ease,
                        background-color 0.14s ease;
        }
        div[data-baseweb="input"]:hover,
        div[data-baseweb="select"] > div:hover,
        [data-testid="stTextArea"] textarea:hover {
            border-color: var(--karofi-highlight-mid) !important;
        }
        div[data-baseweb="input"]:focus-within,
        div[data-baseweb="select"] > div:focus-within,
        [data-testid="stDateInput"] div[data-baseweb="input"]:focus-within,
        [data-testid="stNumberInput"] div[data-baseweb="input"]:focus-within,
        [data-testid="stTextInput"] div[data-baseweb="input"]:focus-within,
        [data-testid="stTextArea"] textarea:focus {
            border-color: var(--karofi-cyan) !important;
            box-shadow: 0 0 0 2px var(--karofi-cyan) !important;
            background: #FFFFFF !important;
            outline: none !important;
        }
        input:focus-visible,
        textarea:focus-visible {
            outline: none !important;
        }
        li[role="option"][aria-selected="true"],
        [data-baseweb="menu"] li[aria-selected="true"],
        [data-baseweb="calendar"] button[aria-selected="true"] {
            background: var(--karofi-highlight) !important;
        }

        /* Checkbox/radio focus + selection pastel. */
        [data-testid="stCheckbox"] label:hover,
        [data-testid="stRadio"] label:hover {
            color: var(--karofi-cyan-hover);
        }
        [data-testid="stCheckbox"] label:has(input:focus-visible),
        [data-testid="stRadio"] label:has(input:focus-visible) {
            outline: 2px solid var(--karofi-cyan);
            outline-offset: 1px;
            border-radius: 0.35rem;
            background: var(--karofi-highlight);
        }

        /* ===== Expander / tabs / divider ===== */
        [data-testid="stExpander"] {
            border: 1px solid rgba(49, 51, 63, 0.15);
            border-radius: 0.45rem;
            box-shadow: none;
            overflow: hidden;
        }
        [data-testid="stExpander"] details summary {
            min-height: 2.15rem;
            padding-top: 0.15rem;
            padding-bottom: 0.15rem;
        }
        [data-testid="stExpander"] details summary p {
            font-weight: 600;
        }

        /* Bước 2: tiêu đề group (vd. "I. Giai đoạn PP") nổi hơn caption đếm task. */
        [class*="st-key-task-group-list-"] [data-testid="stExpander"] details > summary p,
        [class*="st-key-task-group-list-"] [data-testid="stExpander"] details > summary [data-testid="stMarkdownContainer"] p {
            font-size: 1.10rem !important;
            line-height: 1.35 !important;
            font-weight: 700 !important;
            color: #1B2B34 !important;
        }

        /* Fallback Streamlit cũ: render_stateful_expander dùng toggle làm group header. */
        [class*="st-key-task-group-list-"] [data-testid="stToggle"] label p {
            font-size: 1.10rem !important;
            line-height: 1.35 !important;
            font-weight: 700 !important;
            color: #1B2B34 !important;
        }
        [data-testid="stExpander"] details > summary:hover {
            background: var(--karofi-highlight);
        }
        [data-testid="stExpander"] details > summary:hover p,
        [data-testid="stExpander"] details > summary:hover svg {
            color: var(--karofi-cyan-hover) !important;
            fill: var(--karofi-cyan-hover) !important;
        }
        [data-testid="stExpanderDetails"] {
            padding-top: 0.25rem !important;
            padding-bottom: 0.35rem !important;
        }
        button[data-baseweb="tab"][aria-selected="true"] {
            color: var(--karofi-cyan-hover) !important;
            font-weight: 650;
        }
        div[data-baseweb="tab-highlight"] {
            background-color: var(--karofi-cyan) !important;
        }
        hr {
            margin-top: 0.3rem;
            margin-bottom: 0.3rem;
            border: 0;
            border-top: 1px solid var(--karofi-highlight-mid);
        }

        /* ===== Task compact + zebra row ===== */
        [class*="st-key-task-row-even-"] {
            background: #F0F9FC !important;
            border-radius: 8px;
            padding: 6px 8px !important;
            margin: 0.12rem 0 0.24rem 0 !important;
            box-sizing: border-box;
        }
        [class*="st-key-task-row-odd-"] {
            background: #FFFFFF !important;
            border-radius: 8px;
            padding: 6px 8px !important;
            margin: 0.12rem 0 0.24rem 0 !important;
            box-sizing: border-box;
        }

        /* Checkbox | STT | Tên task cùng baseline; STT cố định để mọi row thẳng cột. */
        [class*="st-key-task-row-"] [data-testid="stHorizontalBlock"]:has(.task-head) {
            align-items: center !important;
        }
        .task-head {
            display: flex;
            align-items: center;
            gap: 8px;
            width: 100%;
            min-width: 0;
            min-height: 1.8rem;
        }
        .task-stt {
            flex: 0 0 2.4rem;
            width: 2.4rem;
            text-align: right;
            color: #3A4A54;
            font-weight: 600;
            line-height: 1.35;
            white-space: nowrap;
        }
        .task-title {
            flex: 1 1 auto;
            min-width: 0;
            font-weight: 700;
            line-height: 1.35;
            color: #1B2B34;
            overflow-wrap: anywhere;
        }

        /* Input/select/date trong task row: nền trắng, viền nhẹ, chữ ấm và rõ. */
        [class*="st-key-task-row-"] div[data-baseweb="input"],
        [class*="st-key-task-row-"] div[data-baseweb="select"] > div,
        [class*="st-key-task-row-"] [data-testid="stTextArea"] textarea {
            background: #FFFFFF !important;
            border-color: #D7E2EA !important;
            box-shadow: none !important;
        }
        [class*="st-key-task-row-"] div[data-baseweb="input"] input,
        [class*="st-key-task-row-"] [data-testid="stTextInput"] input,
        [class*="st-key-task-row-"] [data-testid="stNumberInput"] input,
        [class*="st-key-task-row-"] [data-testid="stDateInput"] input,
        [class*="st-key-task-row-"] [data-baseweb="select"] input,
        [class*="st-key-task-row-"] [data-testid="stTextArea"] textarea {
            background: #FFFFFF !important;
            color: #1B2B34 !important;
        }
        [class*="st-key-task-row-"] div[data-baseweb="select"] > div *,
        [class*="st-key-task-row-"] div[data-baseweb="input"] * {
            color: #1B2B34;
        }
        [class*="st-key-task-row-"] div[data-baseweb="input"]:focus-within,
        [class*="st-key-task-row-"] div[data-baseweb="select"] > div:focus-within,
        [class*="st-key-task-row-"] [data-testid="stDateInput"] div[data-baseweb="input"]:focus-within,
        [class*="st-key-task-row-"] [data-testid="stNumberInput"] div[data-baseweb="input"]:focus-within,
        [class*="st-key-task-row-"] [data-testid="stTextInput"] div[data-baseweb="input"]:focus-within,
        [class*="st-key-task-row-"] [data-testid="stTextArea"] textarea:focus {
            background: #FFFFFF !important;
            border-color: #00AEEF !important;
            box-shadow: 0 0 0 1.5px #00AEEF !important;
            outline: none !important;
        }
        [class*="st-key-task-row-"] [data-testid="stWidgetLabel"] p,
        [class*="st-key-task-row-"] label p,
        [class*="st-key-task-row-"] .stCaption {
            color: #5B6B76 !important;
        }
        .task-info-icon {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 1.28rem;
            height: 1.28rem;
            margin-top: 0.15rem;
            border-radius: 999px;
            background: var(--karofi-highlight);
            border: 1px solid var(--karofi-highlight-mid);
            color: #007FAE;
            font-size: 0.76rem;
            font-weight: 800;
            cursor: help;
            user-select: none;
        }
        .task-info-placeholder {
            visibility: hidden;
            pointer-events: none;
        }
        .task-separator {
            height: 1px;
            margin: 0.22rem 0 0.28rem 0;
            background: var(--karofi-separator);
        }
        .karofi-selection-count {
            display: inline-block;
            padding: 0.25rem 0.55rem;
            border-radius: 999px;
            background: var(--karofi-highlight);
            border: 1px solid var(--karofi-highlight-mid);
            color: #007FAE;
            font-weight: 700;
            white-space: nowrap;
        }
        .stCaption {
            line-height: 1.25;
        }
        [data-testid="stMetricValue"] {
            font-weight: 650;
        }
        .stMarkdown a,
        [data-testid="stCaptionContainer"] a {
            color: var(--karofi-cyan-hover) !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

def load_source_file() -> tuple[bytes | None, str]:
    uploaded_file = st.sidebar.file_uploader(
        "File WBS Excel",
        type=["xlsx"],
        key="source_file_uploader",
        help="File đã nạp được giữ trong session khi bạn tick/chỉnh task.",
    )

    if uploaded_file is not None:
        file_bytes = uploaded_file.getvalue()
        if file_bytes:
            st.session_state[SOURCE_BYTES_KEY] = file_bytes
            st.session_state[SOURCE_NAME_KEY] = uploaded_file.name
            return file_bytes, uploaded_file.name

    stored_bytes = st.session_state.get(SOURCE_BYTES_KEY)
    stored_name = clean_text(st.session_state.get(SOURCE_NAME_KEY))
    if isinstance(stored_bytes, bytes) and stored_bytes:
        return stored_bytes, stored_name or "workbook.xlsx"

    if DEFAULT_TEMPLATE_PATH.exists():
        file_bytes = DEFAULT_TEMPLATE_PATH.read_bytes()
        st.session_state[SOURCE_BYTES_KEY] = file_bytes
        st.session_state[SOURCE_NAME_KEY] = DEFAULT_TEMPLATE_PATH.name
        return file_bytes, DEFAULT_TEMPLATE_PATH.name

    return None, ""


def render_brand_header() -> None:
    """Header brand độc lập với Gantt; logo luôn contain và không bị crop."""
    logo_markup = '<span class="karofi-brand-logo-fallback">KAROFI</span>'
    if LOGO_PATH.exists():
        try:
            import base64

            logo_b64 = base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
            logo_markup = (
                '<img src="data:image/png;base64,' + logo_b64 + '" '
                'alt="Karofi" />'
            )
        except Exception:
            pass

    st.markdown(
        f"""
        <div class="karofi-brand-header">
            <div class="karofi-brand-logo">{logo_markup}</div>
            <div class="karofi-brand-copy">
                <div class="karofi-brand-title">Công cụ chọn task R&amp;D</div>
                <div class="karofi-brand-subtitle">
                    Chọn task theo giai đoạn, chỉnh tiến độ/người phụ trách/Priority/SP và xuất Excel import Jira.
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_sidebar() -> tuple[bytes | None, str, ProjectInfo, Any, list[dict[str, str]]]:
    st.sidebar.markdown("### Nguồn dữ liệu")
    file_bytes, source_name = load_source_file()
    if source_name:
        st.sidebar.caption(f"Đang dùng WBS: {source_name}")

    jira_users, jira_user_source = load_user_jira_directory()
    if jira_users:
        st.sidebar.caption(
            f"User Jira: {jira_user_source} · {len(jira_users)} user active"
        )

    # Placeholder được tạo sớm để mini Gantt luôn nằm ở vùng trên bên trái (sidebar cố định).
    mini_gantt_slot = st.sidebar.empty()

    st.sidebar.divider()
    st.sidebar.markdown("### Thông tin dự án")

    project_code = st.sidebar.text_input(
        "Mã DA", key="project_code", placeholder="Ví dụ: SPM26073"
    )
    project_name = st.sidebar.text_input(
        "Tên DA", key="project_name", placeholder="Ví dụ: Cụm nóng lạnh M26"
    )

    if jira_users:
        project_manager = render_jira_user_selectbox(
            st.sidebar,
            "PM",
            key="project_manager",
            jira_users=jira_users,
            current_value=st.session_state.get("project_manager", ""),
            help="Gõ Full name hoặc username để tìm; giá trị lưu là username Jira.",
        )
        reporter = render_jira_user_selectbox(
            st.sidebar,
            "Reporter",
            key="reporter",
            jira_users=jira_users,
            current_value=st.session_state.get("reporter", ""),
            help="Có thể để trống; Task Reporter sẽ để trống nếu chưa gán.",
        )
    else:
        project_manager = st.sidebar.text_input(
            "PM",
            key="project_manager",
            placeholder="Jira username / email / account ID",
        )
        reporter = st.sidebar.text_input(
            "Reporter",
            key="reporter",
            placeholder="Có thể để trống",
        )

    date_col_1, date_col_2 = st.sidebar.columns(2)
    start_date = date_col_1.date_input(
        "Start Date", value=date.today(), key="project_start_date"
    )
    due_date = date_col_2.date_input(
        "Due Date", value=date.today() + timedelta(days=30), key="project_due_date"
    )

    project_category = st.sidebar.text_input(
        "Loại DA", key="project_category", placeholder="Ví dụ: NPD / Cải tiến / Khuôn"
    )

    project = ProjectInfo(
        project_code=project_code,
        project_name=project_name,
        project_manager=project_manager,
        reporter=reporter,
        start_date=start_date,
        due_date=due_date,
        project_category=project_category,
    )
    return file_bytes, source_name, project, mini_gantt_slot, jira_users


def group_tasks(tasks: list[dict[str, Any]]) -> OrderedDict[str, list[dict[str, Any]]]:
    grouped: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    for task in tasks:
        group_name = clean_text(task.get("group")) or "Khác"
        grouped.setdefault(group_name, []).append(task)
    return grouped


def task_matches_search(
    task: dict[str, Any],
    search_norm: str,
    file_token: str = "",
) -> bool:
    if not search_norm:
        return True
    display_title = (
        task_title_value(file_token, task)
        if file_token
        else clean_text(task.get("content"))
    )
    haystack = normalize_text(
        " ".join(
            [
                clean_text(task.get("group")),
                clean_text(task.get("stt")),
                display_title,
                clean_text(task.get("content")),
                clean_text(task.get("objective")),
                clean_text(task.get("R")),
            ]
        )
    )
    return search_norm in haystack

def truncate_text(value: Any, limit: int = 58) -> str:
    text = single_line(value, "(Không có nội dung)")
    return text if len(text) <= limit else text[: limit - 1].rstrip() + "…"


def render_task_row(
    file_token: str,
    stage: str,
    tasks_by_stage: dict[str, list[dict[str, Any]]],
    task: dict[str, Any],
    project: ProjectInfo,
    jira_users: list[dict[str, str]] | None = None,
    group_name: str = "",
) -> None:
    task_id = clean_text(task.get("task_id"))
    checkbox_key = task_widget_key(file_token, task)
    selected = task_id in get_selected_ids(file_token)

    if checkbox_key not in st.session_state:
        st.session_state[checkbox_key] = selected
    elif bool(st.session_state.get(checkbox_key)) != selected:
        st.session_state[checkbox_key] = selected

    priority_key = task_setting_widget_key(file_token, task, "priority_widget")
    story_key = task_setting_widget_key(file_token, task, "story_point_widget")
    duration_key = task_setting_widget_key(file_token, task, "duration_widget")
    start_key = task_setting_widget_key(file_token, task, "start_date_widget")
    due_kh_key = task_setting_widget_key(file_token, task, "due_kh_date_widget")
    due_key = task_setting_widget_key(file_token, task, "due_date_widget")
    draft_title_key = title_draft_widget_key(file_token, task)

    task_dates = task_dates_value(file_token, task_id, project)

    # Chỉ seed widget state khi key chưa tồn tại. Bulk/callback đã tự đồng bộ key hiện hữu,
    # tránh ghi lại hàng loạt state mỗi fragment rerun.
    defaults: dict[str, Any] = {
        priority_key: task_priority_value(file_token, task_id),
        story_key: task_story_point_value(file_token, task_id),
        duration_key: task_duration_value(file_token, task_id),
        start_key: task_dates["start"],
        due_kh_key: task_dates["due_kh"],
        due_key: task_dates["due"],
    }
    for key, value in defaults.items():
        if key not in st.session_state or st.session_state.get(key) != value:
            st.session_state[key] = value

    reporter_value = task_reporter_value(file_token, task_id, project)
    assignee_value = task_assignee_value(file_token, task_id, task, project)
    if jira_users:
        reporter_value = resolve_jira_username(
            reporter_value,
            jira_users,
            fallback=project.reporter,
        )
        assignee_value = resolve_jira_username(
            assignee_value,
            jira_users,
            fallback="",
        )

    current_title = task_title_value(file_token, task)
    original_title = clean_text(task.get("content")) or "(Không có nội dung)"
    if draft_title_key not in st.session_state:
        st.session_state[draft_title_key] = current_title

    # Hàng 1 giữ layout STT/tên task hiện tại; không tạo user widget nặng ở đây.
    check_col, head_col, info_col, edit_col = st.columns(
        [0.34, 8.95, 0.36, 0.48],
        gap="small",
        vertical_alignment="center",
    )
    check_col.checkbox(
        f"Chọn task {single_line(task.get('stt'), '-')}",
        key=checkbox_key,
        label_visibility="collapsed",
        on_change=sync_task_selection,
        args=(file_token, stage, tasks_by_stage, task_id, checkbox_key, project),
    )
    task_stt = html.escape(single_line(task.get("stt"), "-"))
    head_col.markdown(
        (
            '<div class="task-head">'
            f'<span class="task-stt">{task_stt}</span>'
            f'<div class="task-title">{html.escape(current_title)}</div>'
            '</div>'
        ),
        unsafe_allow_html=True,
    )

    objective = clean_text(task.get("objective"))
    if objective:
        tooltip = html.escape(objective, quote=True).replace("\n", "&#10;")
        info_col.markdown(
            f'<span class="task-info-icon" title="{tooltip}">i</span>',
            unsafe_allow_html=True,
        )
    else:
        # Giữ cột icon luôn có cùng footprint để checkbox/STT/tên/bút không dịch ngang.
        info_col.markdown(
            '<span class="task-info-icon task-info-placeholder">i</span>',
            unsafe_allow_html=True,
        )

    with edit_col.popover("✎"):
        st.caption("Sửa tiêu đề task")
        st.text_input(
            "Tên task",
            key=draft_title_key,
            label_visibility="collapsed",
            placeholder="Nhập tiêu đề task...",
        )
        save_col, cancel_col = st.columns(2, gap="small")
        save_col.button(
            "Lưu",
            key=task_setting_widget_key(file_token, task, "save_title_button"),
            on_click=save_task_title,
            args=(file_token, task_id, original_title, draft_title_key),
            use_container_width=True,
        )
        cancel_col.button(
            "Hủy",
            key=task_setting_widget_key(file_token, task, "cancel_title_button"),
            on_click=cancel_task_title,
            args=(file_token, task_id, original_title, draft_title_key),
            use_container_width=True,
        )

    # Hàng 2: Reporter/Assignee mặc định chỉ là text + nút Đổi.
    # Full user list chỉ mount cho đúng field/task đang mở editor.
    priority_col, story_col, duration_col, reporter_col, assignee_col = st.columns(
        [1.08, 0.68, 1.1, 2.15, 2.15],
        gap="small",
        vertical_alignment="bottom",
    )
    priority_col.selectbox(
        "Priority",
        PRIORITY_OPTIONS,
        key=priority_key,
        on_change=sync_task_priority,
        args=(file_token, task_id, priority_key),
    )
    story_col.selectbox(
        "SP",
        STORY_POINT_OPTIONS,
        key=story_key,
        on_change=sync_task_story_point,
        args=(file_token, task_id, story_key),
        help="Chỉ cho phép 1 / 2 / 3 / 5 / 8 / 13.",
    )
    duration_col.number_input(
        "Số ngày cần thiết",
        min_value=1,
        step=1,
        key=duration_key,
        on_change=sync_task_duration_and_recalculate,
        args=(
            file_token,
            stage,
            tasks_by_stage,
            task_id,
            duration_key,
            start_key,
            due_kh_key,
            due_key,
            project,
        ),
        help="Số ngày công: bỏ Thứ 7, Chủ nhật và ngày lễ Việt Nam theo rule của app.",
    )
    render_lazy_user_field(
        reporter_col,
        label="Reporter",
        file_token=file_token,
        task=task,
        task_id=task_id,
        field="reporter",
        current_value=reporter_value,
        jira_users=jira_users,
        parent_stage=stage,
        parent_group_name=group_name,
    )
    render_lazy_user_field(
        assignee_col,
        label="Assignee",
        file_token=file_token,
        task=task,
        task_id=task_id,
        field="assignee",
        current_value=assignee_value,
        jira_users=jira_users,
        parent_stage=stage,
        parent_group_name=group_name,
    )

    # Hàng 3: date thay đổi => callback yêu cầu full app rerun để Gantt cập nhật.
    start_col, due_kh_col, due_col = st.columns(
        [1, 1, 1], gap="small", vertical_alignment="bottom"
    )
    start_col.date_input(
        "Start Date",
        key=start_key,
        on_change=sync_task_start_and_recalculate,
        args=(
            file_token,
            stage,
            tasks_by_stage,
            task_id,
            start_key,
            due_kh_key,
            due_key,
            project,
        ),
        help="Nếu rơi T7/CN/ngày lễ, app đẩy sang ngày làm việc kế tiếp rồi mới đếm.",
    )
    due_kh_col.date_input(
        "Due Date KH",
        key=due_kh_key,
        on_change=sync_task_manual_date,
        args=(
            file_token,
            stage,
            tasks_by_stage,
            task_id,
            "due_kh",
            due_kh_key,
            project,
        ),
        help="Tự tính = Due Date + 2 ngày lịch; nếu rơi T7/CN/ngày lễ thì đẩy tới ngày làm việc kế tiếp. Có thể sửa tay.",
    )
    due_col.date_input(
        "Due Date",
        key=due_key,
        on_change=sync_task_manual_date,
        args=(
            file_token,
            stage,
            tasks_by_stage,
            task_id,
            "due",
            due_key,
            project,
        ),
        help="Tự tính theo Start Date + số ngày công, bỏ T7/CN/ngày lễ. Có thể sửa tay.",
    )

def render_parser_diagnostics(diagnostics: list[dict[str, Any]]) -> None:
    rows = []
    for item in diagnostics:
        rows.append(
            {
                "Giai đoạn": item.get("sheet"),
                "Sheet thực tế": item.get("actual_sheet"),
                "Cách parse": item.get("method"),
                "Header": item.get("header_row") or "-",
                "Số task": item.get("task_count", 0),
                "Mapping": ", ".join(
                    f"{field}={column}"
                    for field, column in item.get("mapping", {}).items()
                ),
                "Cảnh báo": "; ".join(item.get("warnings", [])),
            }
        )
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)


def validate_project(project: ProjectInfo) -> list[str]:
    errors: list[str] = []
    if not clean_text(project.project_code):
        errors.append("Chưa nhập Mã DA.")
    if not clean_text(project.project_name):
        errors.append("Chưa nhập Tên DA.")
    if not clean_text(project.project_manager):
        errors.append("Chưa nhập PM.")
    if project.due_date < project.start_date:
        errors.append("Due Date dự án phải lớn hơn hoặc bằng Start Date.")
    return errors


def build_gantt_dataframe(
    *,
    file_token: str,
    selected_by_stage: OrderedDict[str, list[dict[str, Any]]],
    project: ProjectInfo,
    include_stage_in_label: bool,
) -> pd.DataFrame:
    """Tạo dữ liệu Gantt chỉ từ các task đã tick.

    ``include_stage_in_label`` được giữ trong signature để không ảnh hưởng nơi gọi cũ,
    nhưng nhãn trục Y luôn rút gọn theo yêu cầu: ``STT · Tên task``.
    Giai đoạn vẫn được thể hiện bằng màu và hover.
    """
    rows: list[dict[str, Any]] = []
    for stage, tasks in selected_by_stage.items():
        for task in tasks:
            task_id = clean_text(task.get("task_id"))
            dates = task_dates_value(file_token, task_id, project)
            stt = single_line(task.get("stt"), "-")
            display_title = task_title_value(file_token, task)
            short_name = truncate_text(display_title, 42)
            y_label = f"{stt} · {short_name}"

            rows.append(
                {
                    "Giai đoạn": stage,
                    "STT": stt,
                    "Task": y_label,
                    # Dùng key riêng để tránh Plotly gộp hai task có cùng nhãn hiển thị.
                    "Task Key": f"{task_id}||row={task.get('source_row', '')}",
                    "Tên task": single_line(display_title, "-"),
                    "Start Date": dates["start"],
                    # Plotly timeline dùng x_end dạng exclusive về mặt hiển thị;
                    # +1 ngày giúp task 1 ngày vẫn có thanh nhìn thấy, hover vẫn ghi Due Date thật.
                    "Bar End": dates["due"] + timedelta(days=1),
                    "Due Date": format_gantt_date(dates["due"]),
                    "Due Date KH": format_gantt_date(dates["due_kh"]),
                    "SP": task_story_point_value(file_token, task_id),
                    "Assignee": task_assignee_value(
                        file_token, task_id, task, project
                    ),
                }
            )
    return pd.DataFrame(rows)


def _gantt_stage_color_map(stages: Iterable[str]) -> dict[str, str]:
    """Màu stage ổn định giữa Gantt tổng thể và Gantt giai đoạn."""
    palette = px.colors.qualitative.Plotly
    ordered_stages = list(OrderedDict.fromkeys([*EXPECTED_SHEETS, *list(stages)]))
    return {
        stage: palette[index % len(palette)]
        for index, stage in enumerate(ordered_stages)
    }


def _gantt_data_extent(gantt_df: pd.DataFrame) -> tuple[pd.Timestamp, pd.Timestamp]:
    """Biên dữ liệu thật của Gantt, bắt đầu đúng từ min Start của task đã vẽ."""
    full_start = gantt_df["Start Date"].min().normalize()
    full_end = gantt_df["Bar End"].max().normalize()
    if full_end <= full_start:
        full_end = full_start + pd.Timedelta(days=1)
    return full_start, full_end


def _gantt_monday_ticks(
    full_start: pd.Timestamp,
    full_end: pd.Timestamp,
) -> tuple[list[pd.Timestamp], list[str]]:
    """Tick mini Gantt đúng các ngày Thứ 2, label dd/mm."""
    first_monday = full_start + pd.Timedelta(days=(7 - full_start.weekday()) % 7)
    tickvals: list[pd.Timestamp] = []
    cursor = first_monday.normalize()
    while cursor <= full_end:
        tickvals.append(cursor)
        cursor += pd.Timedelta(days=7)
    return tickvals, [value.strftime("%d/%m") for value in tickvals]


def _gantt_horizontal_window(
    *,
    gantt_df: pd.DataFrame,
    chart_key: str,
    max_visible_days: int,
    compact: bool,
) -> tuple[pd.Timestamp, pd.Timestamp, pd.Timestamp, pd.Timestamp, int]:
    """Tạo cửa sổ X đồng bộ cho header/body và thanh kéo pan ngang.

    Streamlit không phát sự kiện Plotly relayout giữa hai chart tách rời, vì vậy dùng
    một slider offset ngày làm navigator. Cách này giữ header và body luôn cùng range X
    trên Streamlit Cloud, thay vì cho hai Plotly pan độc lập rồi bị lệch nhau.
    """
    full_start, full_end = _gantt_data_extent(gantt_df)
    span_days = max(
        1,
        int(math.ceil((full_end - full_start).total_seconds() / (24 * 60 * 60))),
    )
    window_days = max(1, min(int(max_visible_days), span_days))
    max_offset = max(0, span_days - window_days)

    navigator_key = f"gantt_x_offset::{chart_key}"
    current_offset = st.session_state.get(navigator_key, 0)
    try:
        current_offset = int(current_offset)
    except (TypeError, ValueError):
        current_offset = 0
    current_offset = max(0, min(current_offset, max_offset))
    st.session_state[navigator_key] = current_offset

    if max_offset > 0:
        st.slider(
            "Pan ngang Gantt",
            min_value=0,
            max_value=max_offset,
            step=1,
            key=navigator_key,
            label_visibility="collapsed",
            help=(
                "Kéo để dịch cửa sổ ngày sang trái/phải. Header ngày và body task "
                "được cập nhật cùng một range X."
            ),
        )
        current_offset = int(st.session_state.get(navigator_key, current_offset))

    visible_start = full_start + pd.Timedelta(days=current_offset)
    visible_end = visible_start + pd.Timedelta(days=window_days)
    if visible_end > full_end:
        visible_end = full_end
        visible_start = max(full_start, visible_end - pd.Timedelta(days=window_days))

    if max_offset > 0:
        prefix = "↔" if compact else "↔ Pan ngang"
        st.caption(
            f"{prefix}: {visible_start.strftime('%d/%m/%Y')} → "
            f"{visible_end.strftime('%d/%m/%Y')} · cửa sổ {window_days} ngày"
        )

    return full_start, full_end, visible_start, visible_end, window_days


def _add_gantt_weekend_bands(
    fig: go.Figure,
    range_start: pd.Timestamp,
    range_end: pd.Timestamp,
) -> None:
    """Tô nền cuối tuần đúng màu #E8EEF2 trong cửa sổ đang xem."""
    day_cursor = range_start.normalize()
    last_day = range_end.normalize() + pd.Timedelta(days=1)

    while day_cursor < last_day:
        if day_cursor.weekday() >= 5:
            fig.add_shape(
                type="rect",
                x0=day_cursor,
                x1=day_cursor + pd.Timedelta(days=1),
                y0=0,
                y1=1,
                xref="x",
                yref="paper",
                fillcolor="#E8EEF2",
                opacity=0.88,
                line=dict(width=0),
                layer="below",
            )
        day_cursor += pd.Timedelta(days=1)


def _add_gantt_holiday_bands(
    fig: go.Figure,
    range_start: pd.Timestamp,
    range_end: pd.Timestamp,
) -> None:
    """Tô rất nhạt ngày lễ Việt Nam; tuyệt đối không hiện lịch âm trên Gantt."""
    day_cursor = range_start.normalize()
    last_day = range_end.normalize() + pd.Timedelta(days=1)
    while day_cursor < last_day:
        if is_vietnam_holiday(day_cursor.date()):
            fig.add_shape(
                type="rect",
                x0=day_cursor,
                x1=day_cursor + pd.Timedelta(days=1),
                y0=0,
                y1=1,
                xref="x",
                yref="paper",
                fillcolor="#FFE8CC",
                opacity=0.68,
                line=dict(width=0),
                layer="below",
            )
        day_cursor += pd.Timedelta(days=1)


def _add_left_aligned_task_labels(
    *,
    fig: go.Figure,
    task_order: list[str],
    task_labels: list[str],
    left_margin: int,
    font_size: int,
) -> None:
    """Vẽ nhãn Y bằng annotation xanchor=left để căn trái thật sự.

    Plotly mặc định dùng text-anchor=end cho tick Y ở phía trái. Annotation đặt tại
    mép trái của figure giúp STT · tên task luôn bắt đầu cùng một lề và không bị cắt.
    """
    label_xshift = -max(24, int(left_margin)) + 8
    for task_key, task_label in zip(task_order, task_labels):
        fig.add_annotation(
            x=0,
            y=task_key,
            xref="paper",
            yref="y",
            xshift=label_xshift,
            text=html.escape(single_line(task_label, "-")),
            showarrow=False,
            xanchor="left",
            yanchor="middle",
            align="left",
            font=dict(size=font_size, color="#31333F"),
        )


def render_gantt_chart(
    *,
    dataframe: pd.DataFrame,
    chart_key: str,
    use_stage_colors: bool,
    row_height_px: int = 15,
    max_visible_rows: int = 25,
    max_visible_days: int = 60,
    tick_mode: str = "daily",
    left_margin: int = 280,
    right_margin: int = 20,
    header_height: int = 82,
    header_top_margin: int = 48,
    x_tick_font_size: int = 9,
    y_tick_font_size: int = 9,
    bar_width: float = 0.62,
    compact_navigator: bool = False,
) -> None:
    """Render Gantt header sticky + body cuộn dọc với range X đồng bộ.

    - ``max_visible_days``: mini=50, main=60, wide=90.
    - ``tick_mode='weekly_monday'``: chỉ tick Thứ 2 cho mini.
    - ``max_visible_rows``: main khoảng 25 task; vượt quá sẽ cuộn dọc body.
    - Pan ngang dùng slider offset chung để header/body không bao giờ lệch range.
    """
    if dataframe.empty:
        st.caption("Chưa chọn task")
        return

    gantt_df = dataframe.copy()
    gantt_df["Start Date"] = pd.to_datetime(gantt_df["Start Date"])
    gantt_df["Bar End"] = pd.to_datetime(gantt_df["Bar End"])

    task_order = gantt_df["Task Key"].tolist()
    task_labels = gantt_df["Task"].tolist()
    stage_color_map = _gantt_stage_color_map(gantt_df["Giai đoạn"].tolist())

    (
        full_start,
        full_end,
        visible_start,
        visible_end,
        _window_days,
    ) = _gantt_horizontal_window(
        gantt_df=gantt_df,
        chart_key=chart_key,
        max_visible_days=max_visible_days,
        compact=compact_navigator,
    )

    one_day_ms = 24 * 60 * 60 * 1000
    xaxis_common: dict[str, Any] = {
        "type": "date",
        "range": [visible_start, visible_end],
        "showgrid": True,
        "gridcolor": "rgba(128,128,128,0.18)",
        "gridwidth": 1,
        # Hai Plotly tách header/body không có relayout callback chung trong Streamlit.
        # Khoá direct pan để tránh lệch; navigator phía trên là pan ngang đồng bộ.
        "fixedrange": True,
        "title": None,
    }

    if tick_mode == "weekly_monday":
        monday_values, monday_labels = _gantt_monday_ticks(full_start, full_end)
        xaxis_common.update(
            tickmode="array",
            tickvals=monday_values,
            ticktext=monday_labels,
        )
        tick_angle = 0
    else:
        xaxis_common.update(
            tick0=full_start.normalize(),
            dtick=one_day_ms,
            tickformat="%d/%m",
        )
        tick_angle = -45

    # -------------------- A. HEADER NGÀY: ngoài body scroll --------------------
    header_fig = go.Figure()
    header_fig.add_trace(
        go.Scatter(
            x=[visible_start, visible_end],
            y=[0, 0],
            mode="markers",
            marker=dict(opacity=0),
            hoverinfo="skip",
            showlegend=False,
        )
    )
    header_fig.update_xaxes(
        **xaxis_common,
        side="top",
        showticklabels=True,
        ticks="outside",
        ticklen=3,
        tickangle=tick_angle,
        tickfont=dict(size=x_tick_font_size),
        showline=True,
        linewidth=1,
        linecolor="rgba(128,128,128,0.35)",
    )
    header_fig.update_yaxes(visible=False, fixedrange=True)
    header_fig.update_layout(
        height=header_height,
        margin=dict(l=left_margin, r=right_margin, t=header_top_margin, b=0),
        showlegend=False,
        hovermode=False,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
    )

    _add_gantt_weekend_bands(header_fig, visible_start, visible_end)
    _add_gantt_holiday_bands(header_fig, visible_start, visible_end)

    today_ts = pd.Timestamp(date.today())
    if visible_start <= today_ts <= visible_end:
        header_fig.add_vline(x=today_ts, line_dash="dash", line_width=1)
        header_fig.add_annotation(
            x=today_ts,
            y=1,
            xref="x",
            yref="paper",
            text="Hôm nay",
            showarrow=False,
            yshift=6,
            font=dict(size=max(7, x_tick_font_size)),
        )

    st.plotly_chart(
        header_fig,
        use_container_width=True,
        config={"displayModeBar": False, "scrollZoom": False},
        key=f"{chart_key}::header",
    )

    # -------------------- B. BODY TASK: toàn bộ task + cuộn dọc --------------------
    body_fig = px.timeline(
        gantt_df,
        x_start="Start Date",
        x_end="Bar End",
        y="Task Key",
        color="Giai đoạn" if use_stage_colors else None,
        color_discrete_map=stage_color_map if use_stage_colors else None,
        custom_data=[
            "Giai đoạn",
            "Tên task",
            "Due Date",
            "Due Date KH",
            "SP",
            "Assignee",
        ],
    )

    if not use_stage_colors:
        stage_name = clean_text(gantt_df.iloc[0]["Giai đoạn"])
        body_fig.update_traces(marker_color=stage_color_map.get(stage_name))

    body_fig.update_traces(
        width=bar_width,
        hovertemplate=(
            "<b>%{customdata[1]}</b><br>"
            "Giai đoạn: %{customdata[0]}<br>"
            "Due Date: %{customdata[2]}<br>"
            "Due Date KH: %{customdata[3]}<br>"
            "SP: %{customdata[4]}<br>"
            "Assignee: %{customdata[5]}<extra></extra>"
        ),
    )
    body_fig.update_xaxes(
        **xaxis_common,
        showticklabels=False,
        ticks="",
        showline=False,
        zeroline=False,
    )
    body_fig.update_yaxes(
        title=None,
        autorange="reversed",
        categoryorder="array",
        categoryarray=task_order,
        tickmode="array",
        tickvals=task_order,
        ticktext=[""] * len(task_order),
        showticklabels=False,
        ticks="",
        automargin=False,
        fixedrange=True,
    )

    _add_left_aligned_task_labels(
        fig=body_fig,
        task_order=task_order,
        task_labels=task_labels,
        left_margin=left_margin,
        font_size=y_tick_font_size,
    )

    _add_gantt_weekend_bands(body_fig, visible_start, visible_end)
    _add_gantt_holiday_bands(body_fig, visible_start, visible_end)
    if visible_start <= today_ts <= visible_end:
        body_fig.add_vline(x=today_ts, line_dash="dash", line_width=1)

    row_height_px = max(10, int(row_height_px))
    max_visible_rows = max(1, int(max_visible_rows))
    natural_body_height = max(44, row_height_px * len(gantt_df) + 12)
    max_body_height = max(44, row_height_px * max_visible_rows + 12)
    body_fig.update_layout(
        height=natural_body_height,
        margin=dict(l=left_margin, r=right_margin, t=2, b=4),
        bargap=0.06,
        bargroupgap=0.0,
        hovermode="closest",
        showlegend=False,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
    )

    body_plot_kwargs = {
        "use_container_width": True,
        "config": {"displayModeBar": False, "scrollZoom": False},
        "key": f"{chart_key}::body",
    }

    # Header nằm ngoài container nên vẫn thấy khi user cuộn dọc danh sách task.
    if natural_body_height > max_body_height and CONTAINER_HEIGHT_SUPPORTED:
        with st.container(height=max_body_height, border=False):
            st.plotly_chart(body_fig, **body_plot_kwargs)
    else:
        st.plotly_chart(body_fig, **body_plot_kwargs)


def _apply_wide_gantt_css(wide_gantt_mode: bool) -> None:
    """Wide mode chỉ tác động sidebar + container Gantt chính, không kéo workflow."""
    if not wide_gantt_mode:
        return
    st.markdown(
        """
        <style>
        section[data-testid="stSidebar"] {
            display: none !important;
        }

        /* Full-bleed CHỈ cho Gantt chính. Workflow Bước 1-4 vẫn bị khóa 1200px. */
        [class*="st-key-karofi-gantt-main-"] {
            width: calc(100% + 2.30rem) !important;
            max-width: none !important;
            margin-left: -1.15rem !important;
            margin-right: -1.15rem !important;
            padding-left: 1rem !important;
            padding-right: 1rem !important;
            box-sizing: border-box;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_gantt_section(
    *,
    file_token: str,
    tasks_by_stage: OrderedDict[str, list[dict[str, Any]]],
    selected_stage: str,
    project: ProjectInfo,
    wide_gantt_mode: bool,
) -> None:
    """Main Gantt: 60 ngày / 25 task; wide mode: 90 ngày và full ngang."""
    st.markdown("### Tiến độ Gantt")
    tab_all, tab_stage = st.tabs(["Gantt tổng thể", "Gantt giai đoạn đang chọn"])

    main_visible_days = 90 if wide_gantt_mode else 60
    main_left_margin = 260 if wide_gantt_mode else 275
    main_right_margin = 10 if wide_gantt_mode else 18

    with tab_all:
        selected_all: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
        for stage, tasks in tasks_by_stage.items():
            chosen = selected_tasks_for_stage(file_token, tasks)
            if chosen:
                selected_all[stage] = chosen

        if not selected_all:
            st.caption("Chưa chọn task")
        else:
            gantt_all = build_gantt_dataframe(
                file_token=file_token,
                selected_by_stage=selected_all,
                project=project,
                include_stage_in_label=True,
            )
            render_gantt_chart(
                dataframe=gantt_all,
                chart_key=f"gantt_all::{file_token}::{int(wide_gantt_mode)}",
                use_stage_colors=True,
                row_height_px=15,
                max_visible_rows=25,
                max_visible_days=main_visible_days,
                tick_mode="daily",
                left_margin=main_left_margin,
                right_margin=main_right_margin,
                header_height=72,
                header_top_margin=40,
                x_tick_font_size=10 if wide_gantt_mode else 11,
                y_tick_font_size=10,
                bar_width=0.56,
                compact_navigator=False,
            )

    with tab_stage:
        stage_tasks = selected_tasks_for_stage(
            file_token, tasks_by_stage.get(selected_stage, [])
        )
        if not stage_tasks:
            st.caption("Chưa chọn task")
        else:
            stage_selected: OrderedDict[str, list[dict[str, Any]]] = OrderedDict(
                [(selected_stage, stage_tasks)]
            )
            gantt_stage = build_gantt_dataframe(
                file_token=file_token,
                selected_by_stage=stage_selected,
                project=project,
                include_stage_in_label=False,
            )
            render_gantt_chart(
                dataframe=gantt_stage,
                chart_key=(
                    f"gantt_stage::{file_token}::{slugify(selected_stage)}::"
                    f"{int(wide_gantt_mode)}"
                ),
                use_stage_colors=False,
                row_height_px=15,
                max_visible_rows=25,
                max_visible_days=main_visible_days,
                tick_mode="daily",
                left_margin=main_left_margin,
                right_margin=main_right_margin,
                header_height=72,
                header_top_margin=40,
                x_tick_font_size=10 if wide_gantt_mode else 11,
                y_tick_font_size=10,
                bar_width=0.56,
                compact_navigator=False,
            )


def render_mini_gantt_sidebar(
    *,
    slot: Any,
    file_token: str,
    tasks_by_stage: OrderedDict[str, list[dict[str, Any]]],
    selected_stage: str,
    project: ProjectInfo,
) -> None:
    """OPTION 1 mini Gantt: Monday ticks, cửa sổ tối đa 50 ngày, pan ngang đồng bộ."""
    slot.empty()
    with slot.container():
        show_key = f"show_mini_gantt::{file_token}"
        if show_key not in st.session_state:
            st.session_state[show_key] = True
        show_mini = st.toggle("Hiện mini Gantt", key=show_key)
        if not show_mini:
            return

        selected_all: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
        for stage, tasks in tasks_by_stage.items():
            chosen = selected_tasks_for_stage(file_token, tasks)
            if chosen:
                selected_all[stage] = chosen

        selected_count = sum(len(tasks) for tasks in selected_all.values())
        if not selected_all:
            st.caption("Mini Gantt · chưa tick task")
            return

        gantt_df = build_gantt_dataframe(
            file_token=file_token,
            selected_by_stage=selected_all,
            project=project,
            include_stage_in_label=True,
        )
        if gantt_df.empty:
            return

        # Sidebar rộng ~1/3 màn hình: truncate hiển thị, full title vẫn nằm trong hover.
        gantt_df = gantt_df.copy()
        gantt_df["Task"] = [truncate_text(value, 30) for value in gantt_df["Task"]]

        st.caption(
            f"Mini Gantt tổng thể · {selected_count} task · tick ngày theo Thứ 2"
        )
        render_gantt_chart(
            dataframe=gantt_df,
            chart_key=f"mini_gantt_all::{file_token}",
            use_stage_colors=True,
            row_height_px=14,
            max_visible_rows=32,
            max_visible_days=50,
            tick_mode="weekly_monday",
            left_margin=168,
            right_margin=6,
            header_height=58,
            header_top_margin=28,
            x_tick_font_size=10,
            y_tick_font_size=10,
            bar_width=0.54,
            compact_navigator=True,
        )

# ============================================================
# 9. WORKFLOW FRAGMENT: GANTT, CHỌN TASK, PREVIEW VÀ XUẤT
# ============================================================


@fragment
def render_task_workflow_fragment(
    *,
    file_token: str,
    tasks_by_stage: OrderedDict[str, list[dict[str, Any]]],
    selected_stage: str,
    project: ProjectInfo,
    jira_users: list[dict[str, str]] | None = None,
) -> None:
    # Callback checkbox/date chỉ set cờ. Tại đây fragment đang thực sự chạy,
    # nên st.rerun() sẽ nâng đúng thành full-app rerun và Gantt ngoài fragment
    # nhận selected_ids/dates mới ngay trong cùng interaction.
    consume_gantt_refresh_and_rerun(file_token)

    st.divider()
    st.markdown("### Bước 2. Chọn task + chỉnh nhanh")

    st.caption("⚡ Bước 2-4 chạy trong fragment riêng: search/Priority/SP/Đổi người không rebuild Gantt.")

    stage_tasks = tasks_by_stage[selected_stage]
    selected_current = selected_tasks_for_stage(file_token, stage_tasks)

    select_col, clear_col, search_col, count_col = st.columns(
        [1.15, 1.15, 3.8, 1.35], gap="small", vertical_alignment="bottom"
    )
    select_col.button(
        "Chọn tất cả",
        key=f"select_all::{file_token}::{slugify(selected_stage)}",
        on_click=set_stage_selection,
        args=(file_token, selected_stage, tasks_by_stage, True, project),
        use_container_width=True,
    )
    clear_col.button(
        "Bỏ chọn",
        key=f"clear_all::{file_token}::{slugify(selected_stage)}",
        on_click=set_stage_selection,
        args=(file_token, selected_stage, tasks_by_stage, False, project),
        use_container_width=True,
    )
    search_text = search_col.text_input(
        "Tìm task",
        key=f"task_search::{file_token}::{slugify(selected_stage)}",
        placeholder="Tìm theo nội dung, nhóm, mục tiêu hoặc PIC...",
        label_visibility="collapsed",
    )
    count_col.markdown(
        f'<span class="karofi-selection-count">{len(selected_current)}/{len(stage_tasks)} đã chọn</span>',
        unsafe_allow_html=True,
    )

    # ---------- Thanh gán nhanh: chuỗi áp dụng toàn cục; Priority/SP/people theo stage hiện tại ----------
    st.markdown("#### Gán nhanh task đã tick")
    stage_slug = slugify(selected_stage)

    chain_suggest_key = chain_suggest_toggle_key(file_token, selected_stage)
    chain_shift_key = chain_shift_toggle_key(file_token, selected_stage)
    if chain_suggest_key not in st.session_state:
        st.session_state[chain_suggest_key] = True
    if chain_shift_key not in st.session_state:
        st.session_state[chain_shift_key] = False

    chain_suggest_col, chain_shift_col, chain_apply_col = st.columns(
        [2.0, 2.15, 2.35], gap="small", vertical_alignment="bottom"
    )
    chain_suggest_col.toggle(
        "Gợi ý chuỗi khi tick task mới",
        key=chain_suggest_key,
        on_change=handle_chain_suggest_toggle,
        args=(file_token, selected_stage, tasks_by_stage, project),
        help=(
            "Task mới tick lấy Start từ Due task đã tick gần nhất đứng trước. "
            "Nếu chuyển giai đoạn, Start là ngày làm việc kế tiếp sau Due cuối giai đoạn trước."
        ),
    )
    chain_shift_col.toggle(
        "Tự dịch task phía sau khi sửa ngày",
        key=chain_shift_key,
        help="Chỉ dịch task phía sau chưa sửa lịch thủ công; task manual được giữ làm mốc khóa.",
    )
    chain_apply_col.button(
        "Áp dụng chuỗi tuần tự cho task đã tick",
        key=f"apply_chain::{file_token}::{stage_slug}",
        on_click=apply_sequential_chain_to_all_selected,
        args=(file_token, tasks_by_stage, selected_stage, project),
        use_container_width=True,
        help="Áp dụng theo thứ tự toàn bộ task đã tick: giai đoạn trước → giai đoạn sau.",
    )
    st.caption(
        "Task mới: Start = Due task trước (kể cả task cuối giai đoạn trước). "
        "Bạn vẫn sửa ngày thủ công được."
    )

    bulk_priority_key = f"bulk_priority::{file_token}::{stage_slug}"
    bulk_story_key = f"bulk_story_point::{file_token}::{stage_slug}"
    bulk_reporter_key = f"bulk_reporter::{file_token}::{stage_slug}"
    bulk_assignee_key = f"bulk_assignee::{file_token}::{stage_slug}"

    defaults = {
        bulk_priority_key: DEFAULT_TASK_PRIORITY,
        bulk_story_key: DEFAULT_STORY_POINT,
        bulk_reporter_key: clean_text(project.reporter),
        bulk_assignee_key: "",
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value

    bulk_priority_col, bulk_priority_button_col, bulk_story_col, bulk_story_button_col = st.columns(
        [1.25, 2.0, 0.9, 2.0], gap="small", vertical_alignment="bottom"
    )
    bulk_priority_col.selectbox("Priority", PRIORITY_OPTIONS, key=bulk_priority_key)
    bulk_priority_button_col.button(
        "Gán Priority",
        key=f"bulk_assign_priority::{file_token}::{stage_slug}",
        on_click=assign_priority_to_selected_stage,
        args=(file_token, selected_stage, stage_tasks, bulk_priority_key),
        use_container_width=True,
    )
    bulk_story_col.selectbox("SP", STORY_POINT_OPTIONS, key=bulk_story_key)
    bulk_story_button_col.button(
        "Gán SP",
        key=f"bulk_assign_sp::{file_token}::{stage_slug}",
        on_click=assign_story_point_to_selected_stage,
        args=(file_token, selected_stage, stage_tasks, bulk_story_key),
        use_container_width=True,
    )

    bulk_reporter_col, bulk_assignee_col, bulk_people_button_col = st.columns(
        [2.1, 2.1, 2.0], gap="small", vertical_alignment="bottom"
    )
    if jira_users:
        render_jira_user_selectbox(
            bulk_reporter_col,
            "Reporter",
            key=bulk_reporter_key,
            jira_users=jira_users,
            current_value=st.session_state.get(bulk_reporter_key, ""),
            help="Tìm theo Full name hoặc username; giá trị gán là username.",
        )
        render_jira_user_selectbox(
            bulk_assignee_col,
            "Assignee",
            key=bulk_assignee_key,
            jira_users=jira_users,
            current_value=st.session_state.get(bulk_assignee_key, ""),
            help="Tìm theo Full name hoặc username; giá trị gán là username.",
        )
    else:
        bulk_reporter_col.text_input("Reporter", key=bulk_reporter_key)
        bulk_assignee_col.text_input("Assignee", key=bulk_assignee_key)
    bulk_people_button_col.button(
        "Gán Reporter / Assignee",
        key=f"bulk_assign_people::{file_token}::{stage_slug}",
        on_click=assign_people_to_selected_stage,
        args=(
            file_token,
            selected_stage,
            stage_tasks,
            bulk_reporter_key,
            bulk_assignee_key,
        ),
        use_container_width=True,
    )

    feedback = clean_text(
        st.session_state.get(bulk_feedback_key(file_token, selected_stage))
    )
    if feedback:
        st.caption(feedback)

    search_norm = normalize_text(search_text)
    grouped = group_tasks(stage_tasks)
    visible_total = 0

    with st.container(
        key=f"task-group-list-{file_token}-{stage_slug}",
        border=False,
    ):
        for group_index, (group_name, group_items) in enumerate(grouped.items()):
            visible_items = [
                task for task in group_items if task_matches_search(task, search_norm, file_token)
            ]
            if not visible_items:
                continue

            visible_total += len(visible_items)
            selected_group_count = len(
                selected_tasks_for_stage(file_token, group_items)
            )
            label = single_line(group_name, "Khác")

            def render_group_body(
                items: list[dict[str, Any]] = visible_items,
                all_items: list[dict[str, Any]] = group_items,
                selected_count: int = selected_group_count,
            ) -> None:
                detail = f"Đã chọn {selected_count}/{len(all_items)} task"
                if len(items) != len(all_items):
                    detail += f"  ·  Đang hiển thị {len(items)}/{len(all_items)}"
                st.caption(detail)

                # Parity lấy theo vị trí GỐC trong group, không theo danh sách filter/tick.
                # Nhờ vậy CSS class + container key của task không đổi khi rerun.
                stable_positions = {
                    (clean_text(original.get("task_id")), original.get("source_row")): index
                    for index, original in enumerate(all_items)
                }

                for task in items:
                    stable_index = stable_positions.get(
                        (clean_text(task.get("task_id")), task.get("source_row")),
                        0,
                    )
                    parity = "even" if stable_index % 2 == 0 else "odd"
                    row_seed = (
                        f"{file_token}||{selected_stage}||{task.get('task_id', '')}||"
                        f"{task.get('source_row', '')}"
                    ).encode("utf-8", errors="ignore")
                    row_hash = hashlib.sha1(row_seed).hexdigest()[:16]
                    with st.container(
                        key=f"task-row-{parity}-{row_hash}",
                        border=False,
                    ):
                        render_task_row(
                            file_token,
                            selected_stage,
                            tasks_by_stage,
                            task,
                            project,
                            jira_users,
                            group_name,
                        )

            render_stateful_expander(
                file_token=file_token,
                stage=selected_stage,
                group_name=group_name,
                label=label,
                default_open=(group_index == 0),
                force_open=bool(search_norm),
                body=render_group_body,
            )

    if search_norm:
        if visible_total:
            st.caption(f"Kết quả tìm kiếm: {visible_total}/{len(stage_tasks)} task.")
        else:
            st.info("Không tìm thấy task phù hợp. Các task đã tick vẫn được giữ nguyên.")

    st.divider()
    st.markdown("### Bước 3. Preview Jira")

    export_scope = st.radio(
        "Phạm vi xuất",
        [EXPORT_SCOPE_CURRENT, EXPORT_SCOPE_ALL],
        key=f"export_scope::{file_token}",
        horizontal=True,
    )

    selected_by_stage = collect_selected_tasks_for_export(
        file_token=file_token,
        tasks_by_stage=tasks_by_stage,
        selected_stage=selected_stage,
        export_scope=export_scope,
    )
    selected_total = sum(len(tasks) for tasks in selected_by_stage.values())

    jira_rows = build_jira_rows(
        selected_tasks_by_stage=selected_by_stage,
        project=project,
        priority_by_task_id=get_priority_store(file_token),
        story_point_by_task_id=get_story_point_store(file_token),
        dates_by_task_id=get_dates_store(file_token),
        reporter_by_task_id=get_reporter_store(file_token),
        assignee_by_task_id=get_assignee_store(file_token),
        title_by_task_id=get_title_store(file_token),
    )
    export_df = pd.DataFrame(jira_rows, columns=JIRA_COLUMNS)
    preview_df = build_preview_dataframe(export_df)
    epic_count = len(selected_by_stage)
    task_count = selected_total

    def render_preview_body() -> None:
        if selected_total == 0:
            st.info("Chưa có task trong phạm vi xuất đã chọn.")
            return

        st.caption(
            f"Sẽ xuất {epic_count} Epic + {task_count} Task = {len(export_df)} dòng. "
            "Preview dùng đúng 17 cột và chính dữ liệu sẽ ghi vào file Excel tải về."
        )
        st.dataframe(
            preview_df,
            use_container_width=True,
            hide_index=True,
            height=min(560, 38 + 35 * max(1, len(preview_df))),
        )

    render_stateful_expander(
        file_token=file_token,
        stage="EXPORT",
        group_name="PREVIEW",
        label="Xem trước Jira",
        default_open=True,
        force_open=False,
        body=render_preview_body,
    )

    st.markdown("### Bước 4. Xuất Excel Jira")
    project_errors = validate_project(project)
    if selected_total == 0:
        st.warning("Hãy tick ít nhất một task trong phạm vi xuất.")
    for error in project_errors:
        st.warning(error)

    can_export = selected_total > 0 and not project_errors
    if can_export:
        excel_gantt_df = build_excel_gantt_dataframe(
            selected_tasks_by_stage=selected_by_stage,
            project=project,
            story_point_by_task_id=get_story_point_store(file_token),
            dates_by_task_id=get_dates_store(file_token),
            assignee_by_task_id=get_assignee_store(file_token),
            title_by_task_id=get_title_store(file_token),
        )
        excel_bytes = build_excel_bytes(export_df, excel_gantt_df)
        scope_suffix = (
            selected_stage if export_scope == EXPORT_SCOPE_CURRENT else "multi_stage"
        )
        output_name = safe_file_name(
            f"jira_import_{project.project_code}_{scope_suffix}"
        ) + ".xlsx"
        st.download_button(
            "Xuất Excel import Jira",
            data=excel_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            key=f"download::{file_token}::{slugify(export_scope)}::{slugify(selected_stage)}",
        )
    else:
        st.button(
            "Xuất Excel import Jira",
            type="primary",
            use_container_width=True,
            disabled=True,
            key=f"download_disabled::{file_token}",
        )


def render_workflow(
    *,
    file_token: str,
    tasks_by_stage: OrderedDict[str, list[dict[str, Any]]],
    project: ProjectInfo,
    mini_gantt_slot: Any,
    jira_users: list[dict[str, str]] | None = None,
) -> None:
    """Gantt nằm ngoài fragment task; chỉ full-rerun khi selection/date thay đổi."""
    stages_with_tasks = [stage for stage, tasks in tasks_by_stage.items() if tasks]
    stage_selector_key = f"stage_selector::{file_token}"

    if st.session_state.get(stage_selector_key) not in stages_with_tasks:
        st.session_state[stage_selector_key] = stages_with_tasks[0]
    selected_stage = st.session_state[stage_selector_key]

    with st.container(key=f"karofi-workflow-toolbar-{file_token}", border=False):
        wide_key = f"wide_gantt_mode::{file_token}"
        wide_col, wide_note_col = st.columns(
            [1.85, 5.15], gap="small", vertical_alignment="center"
        )
        wide_gantt_mode = wide_col.toggle(
            "Toàn màn hình Gantt · 90 ngày",
            key=wide_key,
            help=(
                "Bật để ẩn sidebar; chỉ nới Gantt chính full ngang và tăng "
                "cửa sổ mặc định lên 90 ngày."
            ),
        )
        wide_note_col.caption(
            "Gantt nằm ngoài fragment Bước 2-4. Search/Priority/SP/Đổi người không vẽ lại chart."
        )
    _apply_wide_gantt_css(wide_gantt_mode)

    if wide_gantt_mode:
        mini_gantt_slot.empty()
    else:
        render_mini_gantt_sidebar(
            slot=mini_gantt_slot,
            file_token=file_token,
            tasks_by_stage=tasks_by_stage,
            selected_stage=selected_stage,
            project=project,
        )

    with st.container(key=f"karofi-gantt-main-{file_token}", border=False):
        render_gantt_section(
            file_token=file_token,
            tasks_by_stage=tasks_by_stage,
            selected_stage=selected_stage,
            project=project,
            wide_gantt_mode=wide_gantt_mode,
        )

    with st.container(key=f"karofi-workflow-centered-{file_token}", border=False):
        st.divider()
        st.markdown("### Bước 1. Chọn giai đoạn")
        selected_stage = st.selectbox(
            "Giai đoạn",
            stages_with_tasks,
            key=stage_selector_key,
            format_func=lambda stage: f"{stage}  ·  {len(tasks_by_stage[stage])} task",
        )

        all_selected = get_selected_ids(file_token)
        selected_stage_count = sum(
            1
            for tasks in tasks_by_stage.values()
            if any(task["task_id"] in all_selected for task in tasks)
        )
        st.caption(
            f"Tổng đã tick: {len(all_selected)} task trong {selected_stage_count} giai đoạn. "
            "Đổi giai đoạn không làm mất lựa chọn hoặc dữ liệu đã chỉnh."
        )

        render_task_workflow_fragment(
            file_token=file_token,
            tasks_by_stage=tasks_by_stage,
            selected_stage=selected_stage,
            project=project,
            jira_users=jira_users,
        )


# ============================================================
# 10. MAIN
# ============================================================


def main() -> None:
    st.set_page_config(
        page_title="Công cụ chọn task R&D",
        page_icon="🧰",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    inject_custom_css()

    file_bytes, source_name, project, mini_gantt_slot, jira_users = render_sidebar()
    render_brand_header()

    if file_bytes is None:
        st.error(
            "Chưa có file nguồn. Hãy upload Excel ở sidebar hoặc đặt jira_template.xlsx cạnh app.py."
        )
        st.stop()

    file_token = hashlib.sha1(file_bytes).hexdigest()[:12]

    try:
        with st.spinner("Đang đọc workbook..."):
            parsed = parse_workbook_bytes(file_bytes)
    except Exception as exc:
        st.error(f"Không đọc được file {source_name}: {exc}")
        st.stop()

    tasks_by_stage: OrderedDict[str, list[dict[str, Any]]] = parsed[
        "tasks_by_stage"
    ]
    initialize_selection(file_token, tasks_by_stage)
    initialize_task_settings(file_token, tasks_by_stage, project, jira_users)

    total_tasks = sum(len(tasks) for tasks in tasks_by_stage.values())
    stages_with_tasks = [stage for stage, tasks in tasks_by_stage.items() if tasks]

    st.caption(
        f"Nguồn: {source_name}  ·  {len(stages_with_tasks)} giai đoạn có task  ·  {total_tasks} task"
    )
    if parsed["missing_sheets"]:
        st.warning("Thiếu sheet chuẩn: " + ", ".join(parsed["missing_sheets"]))

    if not stages_with_tasks:
        st.error("Không parse được task nào từ workbook.")
        with st.expander("Chẩn đoán dữ liệu", expanded=True):
            render_parser_diagnostics(parsed["diagnostics"])
        st.stop()

    render_workflow(
        file_token=file_token,
        tasks_by_stage=tasks_by_stage,
        project=project,
        mini_gantt_slot=mini_gantt_slot,
        jira_users=jira_users,
    )

    st.divider()
    with st.expander("Chẩn đoán dữ liệu", expanded=False):
        render_parser_diagnostics(parsed["diagnostics"])
        st.caption(
            "Nếu một sheet có bố cục đặc biệt, khai báo SHEET_COLUMN_OVERRIDES ở đầu file."
        )


if __name__ == "__main__":
    main()


# ============================================================
# GHI CHÚ RULE NGÀY
# - add_working_days(): tính cả Start là ngày công thứ 1 sau khi loại T7/CN + ngày lễ VN.
# - Tết Âm lịch: mùng 1 -> mùng 5; Giỗ Tổ: 10/3 âm; chuyển âm/dương thuần Python UTC+7.
# - Quốc khánh: 02/09 + 01 ngày liền kề theo rule nội bộ trong _national_day_adjacent_date().
# - Ngày Văn hóa Việt Nam 24/11 áp dụng từ năm 2026.
# - Due Date KH = Due Date + 2 ngày lịch, rồi đẩy tới ngày làm việc tiếp theo nếu cần.
# - User vẫn có thể sửa tay Due Date / Due Date KH; đổi Start hoặc Số ngày sẽ tự tính lại.


# ============================================================
# OPTION 1 - GHI CHÚ LAYOUT
# - Nhãn Y: ẩn ticktext mặc định và vẽ annotation xanchor=left trong left margin.
# - Mini Gantt: tick các Thứ 2, cửa sổ 50 ngày; slider pan ngang đồng bộ header/body.
# - Main Gantt: cửa sổ 60 ngày, vùng nhìn ~25 task; nhiều hơn cuộn dọc.
# - Wide mode: ẩn sidebar như cũ nhưng chỉ container Gantt chính full-bleed, cửa sổ 90 ngày.
# - Bước 1-4 + form/list/preview/export: container riêng max-width 1200px, margin auto.
# - Task row zebra theo index 0-based: 0/2/4... nền #F0F9FC; 1/3/5... nền #FFFFFF.
# - Input trong task row: nền #FFFFFF, viền #D7E2EA, focus #00AEEF.
# - STT + tên task dùng .task-head flex; STT cố định 2.4rem, gap 8px, tên task font-weight 700.
# - Native sidebar collapse không có state Python ổn định; toggle wide là fallback Cloud-safe.
# - Weekend + holiday band chỉ vẽ trong cửa sổ hiện tại; không hiển thị lịch âm.
# - Header brand/logo giữ nguyên vùng an toàn, object-fit contain, không bị Gantt che.
# ============================================================

# ============================================================
# GHI CHÚ CHUỖI TUẦN TỰ
# - Thứ tự chuỗi toàn cục = EXPECTED_SHEETS (PP -> CC -> EV-S0 -> ...), sau đó thứ tự task trong stage.
# - Trong cùng stage: Start task sau = Due task tick trước.
# - Khi chuyển stage: Start task đầu = ngày làm việc kế tiếp sau Due task cuối stage trước
#   (bỏ T7/CN + ngày lễ VN bằng next_working_day_after()).
# - Nếu chưa có task tick nào phía trước trong chuỗi, Start = Start Date dự án.
# - Task manual không bị auto-suggest/auto-shift ghi đè; task manual làm mốc khóa cho đoạn sau.
# - Nút "Áp dụng chuỗi tuần tự" là lệnh chủ động: dựng lại toàn bộ task đã tick ở mọi stage,
#   giữ Số ngày từng task và đưa các task đó về chế độ auto-chain như logic cũ.
# - Khối bulk ngày (Start Date / Số ngày / nút Gán Start + Số ngày) đã được loại bỏ hoàn toàn.
# ============================================================



# ============================================================
# GHI CHÚ USER JIRA + EXPORT
# - Task "Tên đầu viêc" chỉ lấy title đã sửa hoặc content gốc; không nối Tên DA/Mã DA.
# - User Jira: ưu tiên file cạnh app.py theo USER_JIRA_FILENAMES, fallback upload; block có (Inactive) bị loại.
# - Reporter/Assignee/PM dùng username làm value; Full name chỉ dùng để hiển thị/tìm kiếm.
# - Preview web: Start Date / Due Date (KH) / Due Date vẫn hiển thị chuỗi dd/mmm/yy, ví dụ 25/Aug/26.
# - Jira Import: 3 cột ngày được ghi kiểu Excel date thật + number_format DD/MMM/YY; không ép text.
# - Sheet Gantt Excel cũng ghi date thật để chart/công thức không bị phá.
# ============================================================


# ============================================================
# GHI CHÚ TỐI ƯU HIỆU NĂNG 2026-08-26
# - load_jira_users(path) dùng @st.cache_data; jira_users còn được giữ trong session_state.
# - Task row không render selectbox Reporter/Assignee full-list. Mặc định chỉ text + nút Đổi;
#   picker chỉ mount cho đúng task/field đang chỉnh rồi tự đóng sau khi chọn.
# - Bulk Reporter/Assignee vẫn chỉ có 1 selectbox dùng chung mỗi field cho stage hiện tại.
# - Bước 2-4 chạy trong @st.fragment riêng; Gantt/mini Gantt nằm ngoài fragment.
# - Search/Priority/SP/Reporter/Assignee chỉ rerun fragment, không rebuild Gantt.
# - Tick/Chọn tất cả/Bỏ chọn/đổi ngày/áp chuỗi: callback cập nhật store + set cờ gantt_refresh_pending.
# - Ngay đầu thân fragment, cờ được consume rồi st.rerun() nâng thành full-app rerun đúng 1 lần,
#   nên mini Gantt + Gantt chính đọc selected_ids/dates mới ngay sau interaction.
# - Task row parity lấy theo vị trí gốc trong group; container/widget key không phụ thuộc trạng thái tick/search.
# - Widget keys vẫn ổn định theo file_token + task_id + source_row + setting_name; không dùng index search.
# ============================================================


# ============================================================
# GHI CHÚ FIX STATE GROUP 2026-08-26
# - Mỗi group có expander_state_key riêng theo file_token + stage + group_name.
# - default_open chỉ seed ở lần đầu; fragment/full rerun luôn restore state đã lưu.
# - Bấm Đổi/Hủy/chọn Reporter-Assignee pin group cha mở, chỉ editor đúng task được mount.
# - CSS tiêu đề group Bước 2: 1.10rem, font-weight 700; scope riêng task-group-list.
# ============================================================

# ============================================================
# GHI CHÚ FIX ASSIGNEE 2026-08-26
# - Task Assignee không còn fallback từ PM sidebar.
# - Nếu PIC cột R có giá trị, chỉ dùng làm seed cho task chưa từng sửa Assignee.
# - Nếu PIC R trống/không hợp lệ, Assignee task để trống và UI hiển thị "—".
# - User chỉ thay đổi Assignee qua nút Đổi hoặc Gán Reporter / Assignee hàng loạt.
# - Preview/Jira export/Gantt Excel giữ Assignee trống nếu task chưa được gán.
# - Epic vẫn giữ rule Reporter/Assignee theo PM như phiên bản trước.
# ============================================================
