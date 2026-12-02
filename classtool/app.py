"""
메가스터디 러셀대치학원 단과 강좌 [RMS 수업목록(.xls/.xlsx) ↔ 강의계획서 PDF] 종합 검수 시스템
1. 메인 상단 2열 드롭존 & 컨트롤 바:
   - [📊 1. RMS 강좌정보 엑셀 업로드] & [📄 2. 강의계획서 PDF 업로드]
   - [☑️ 판매중지 강좌 제외 (기본값 ON)] 원클릭 토글
   - [📥 통합 결과지 엑셀(.xlsx) 다운로드] & [📋 구글 시트 붙여넣기용 복사] 고정 배치
2. 상단 고정 헤드라인 배너 & 5대 KPI 카드:
   - 유효 강좌수, 판매중지 제외 건수, 총 강좌수, 총 수강생, 결제완료, 미결제 가등록, 결제율(%)
3. 직관적인 4대 핵심 탭 구성:
   - Tab 1: 📈 강사별 수강생 & 월별 누적 통계 (당월 순위 + 월별 누적 피벗 테이블 + 전월 대비 증감 MoM + 드릴다운)
   - Tab 2: 🔍 엑셀 vs PDF 강의계획서 정밀 검수 (7대 항목 정밀 대조 + RMS 판매중지/폐강 의심 경고)
   - Tab 3: ✍️ 맞춤법 교정 & ⚡ 초단축 문장·강의명 제안 (Gemini 3.8 초단축 3종 스타일 + 긴문장 축약)
   - Tab 4: 💾 누적 DB 백업/관리 & 제외 강좌 확인 (판매중지 강좌 리스트 + 누적 DB 백업/복원 + 강사 매핑)
"""

from __future__ import annotations

import hashlib
import importlib
import io
import json
import os
import socket
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

PROJECT_ROOT = Path(__file__).resolve().parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
os.chdir(str(PROJECT_ROOT))

import pandas as pd
import pypdf
import streamlit as st
import streamlit.components.v1 as components

import core.brochure_generator as _brochure_gen_mod
import core.cumulative_db as _cum_db_mod
import core.exporter as _exporter_mod
import core.matcher as _matcher_mod
import core.pdf_extractor as _pdf_extractor_mod
import core.storage_manager as _storage_mgr_mod
import core.text_improver as _text_improver_mod
import core.title_suggester as _title_suggester_mod
import core.version as _version_mod
import parsers.pdf_parser as _pdf_parser_mod
import parsers.rms_parser as _rms_parser_mod

# 핫리로드 시 하위 모듈 변경사항 즉시 반영
importlib.reload(_rms_parser_mod)
importlib.reload(_pdf_parser_mod)
importlib.reload(_text_improver_mod)
importlib.reload(_title_suggester_mod)
importlib.reload(_cum_db_mod)
importlib.reload(_matcher_mod)
importlib.reload(_exporter_mod)
importlib.reload(_storage_mgr_mod)
importlib.reload(_pdf_extractor_mod)
importlib.reload(_brochure_gen_mod)
importlib.reload(_version_mod)

from core.version import APP_VERSION, BUILD_DATE, RELEASE_NOTES
from core.brochure_generator import (
    convert_office_to_pdf_com,
    detect_dominant_month,
    generate_booklet_pptx,
    generate_timetable_xlsx,
    run_brochure_crosscheck,
    strip_leading_category_brackets,
)

from core.cumulative_db import (
    build_pivot_table,
    build_snapshot_pivot_table,
    compare_two_snapshots,
    delete_month_data,
    delete_snapshot_data,
    detect_snapshot_date_from_filename,
    export_enrollment_backup_excel,
    format_short_snapshot_header,
    format_snapshot_label,
    get_available_months,
    get_available_snapshots,
    get_monthly_summary_table,
    import_enrollment_backup,
    load_enrollment_db,
    normalize_snapshot_key,
    upsert_month_data,
    upsert_snapshot_data,
)
from core.exporter import (
    APPS_SCRIPT_SAMPLE_CODE,
    build_all_in_one_master_df,
    build_multi_section_report_tsv,
    export_all_in_one_csv_bytes,
    export_all_sheets_zip_bytes,
    render_google_sheets_copy_button,
    send_all_tabs_to_apps_script,
)
from core.matcher import (
    EXPORT_DISPLAY_COLUMNS,
    InstructorMapper,
    export_ai_titles_only_excel,
    export_crosscheck_to_csv_bytes,
    export_crosscheck_to_excel,
    export_crosscheck_to_tsv_string,
    export_results_to_google_sheets,
    generate_pdf_fix_request_messages,
    run_rms_pdf_crosscheck,
)
from core.pdf_extractor import (
    build_individual_course_pdfs_zip,
    build_instructor_staple_pdfs_zip,
    build_merged_pdf_for_courses,
    calculate_merged_pdf_stats,
    generate_pdf_preview_html,
    group_courses_into_instructor_sets,
    is_exposure_course,
    parse_page_range_str,
    prepare_and_sort_printable_courses,
)
from core.storage_manager import (
    clear_storage,
    detect_google_drive_root,
    get_default_storage_path,
    is_google_drive_path,
    load_stored_file,
    migrate_local_files_to_storage,
    resolve_storage_dir,
    save_stored_file,
)
from core.text_improver import (
    analyze_course_text_content,
    batch_run_external_spelling_parallel,
)
from core.title_suggester import (
    DIRECTION_PROMPTS,
    batch_suggest_course_titles,
    extract_bracket_prefix_and_body,
    extract_course_details_from_pdf_text,
    get_gemini_api_key,
    suggest_course_titles_with_gemini,
)
from parsers.pdf_parser import compute_pdf_hash, parse_syllabus_pdf
from parsers.rms_parser import (
    detect_dominant_year_month,
    extract_rms_summary,
    filter_rms_active_courses,
    generate_instructor_student_summary,
    parse_rms_xls,
)

# -------------------------------------------------------------------------
# 기본 페이지 설정 및 커스텀 CSS
# -------------------------------------------------------------------------
st.set_page_config(
    page_title="러셀대치 RMS ↔ 강의계획서 PDF 종합 검수 시스템",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .main-header {
        background: linear-gradient(90deg, #0f2b46 0%, #1e3a8a 50%, #2563eb 100%);
        color: white;
        padding: 1.15rem 1.5rem;
        border-radius: 10px;
        margin-bottom: 0.8rem;
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
    }
    .main-header h2 {
        color: white !important;
        margin: 0;
        font-size: 1.4rem;
        font-weight: 700;
    }
    .main-header p {
        color: #dbeafe;
        margin: 0.35rem 0 0 0;
        font-size: 0.92rem;
    }
    .rms-headline-banner {
        background: #f0fdf4;
        border: 2px solid #22c55e;
        border-radius: 8px;
        padding: 0.75rem 1.25rem;
        margin-bottom: 0.8rem;
        display: flex;
        align-items: center;
        justify-content: space-between;
    }
    .rms-headline-title {
        font-size: 1.02rem;
        font-weight: 700;
        color: #15803d;
    }
    .proposal-card {
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 8px;
        padding: 0.9rem;
        margin-bottom: 0.8rem;
    }
    .proposal-title {
        font-weight: 700;
        font-size: 0.95rem;
        color: #1e293b;
        margin-bottom: 0.25rem;
    }
    .export-bar-box {
        background: #f8fafc;
        border: 1px solid #cbd5e1;
        padding: 0.75rem 1rem;
        border-radius: 8px;
        margin-bottom: 0.8rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

CONFIG_PATH = PROJECT_ROOT / "config" / "instructor_mapping.json"
USER_SETTINGS_PATH = PROJECT_ROOT / "config" / "user_settings.json"

DEFAULT_USER_SETTINGS: Dict[str, Any] = {
    "target_ym": "2027-01",
    "title_sim_threshold": 55,
    "max_char_threshold": 55,
    "gemini_api_key": "",
    "export_sheet_url": "",
    "exclude_stopped": False,
    "storage_dir": str(get_default_storage_path()),
}


def get_internal_ip() -> str:
    """내 PC의 사내 내부망(LAN) IP 주소를 자동 조회합니다."""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.settimeout(0.1)
        s.connect(("10.255.255.255", 1))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        try:
            return socket.gethostbyname(socket.gethostname())
        except Exception:
            return "127.0.0.1"


def merge_pdf_bytes_list(pdf_files_data: List[Tuple[str, bytes]]) -> Tuple[str, bytes]:
    """다중 업로드된 PDF들을 단일 PDF 바이트로 병합하여 페이지 번호와 1:1 일치시킵니다."""
    valid_items = [(fname, fb) for fname, fb in pdf_files_data if fb and len(fb) > 0]
    if not valid_items:
        return "", b""
    if len(valid_items) == 1:
        return valid_items[0][0], valid_items[0][1]
    writer = pypdf.PdfWriter()
    added_pages = 0
    for _, fbytes in valid_items:
        try:
            reader = pypdf.PdfReader(io.BytesIO(fbytes))
            for page in reader.pages:
                writer.add_page(page)
                added_pages += 1
        except Exception:
            pass
    if added_pages == 0:
        return "", b""
    bio = io.BytesIO()
    writer.write(bio)
    merged_bytes = bio.getvalue()
    if not merged_bytes:
        return "", b""
    first_name = valid_items[0][0]
    return f"{first_name} 외 {len(valid_items) - 1}건", merged_bytes


def style_comparison_dataframe(df: pd.DataFrame) -> Any:
    """
    화면 테이블에 4단계 상태별 색상을 엄격히 분리하여 적용합니다.
    1. 🟢 이상없음 (✅ 정상): 행 #EAFAF1 / 상태 글자 #1E8449 볼드
    2. 🟡 문구오류 (🟡 문구오류 / 확인필요): 행 #FEF9E7 / 상태 셀 #F9E79F / 글자 #9A7D0A 볼드
    3. 🔴 중대한 오류 (🔴 오류 / 🚨): 행 #FADBD8 / 상태·중대오류 셀 #F1948A / 글자 #78281F 볼드
    4. ⚪ PDF 미수록 (⚪ PDF 미수록): 행 #F2F4F4 / 글자 #5D6D7E
    """
    def _apply_row_styles(row: pd.Series) -> List[str]:
        status_val = str(row.get("검수상태", row.get("최종검수상태", ""))).strip()
        crit_val = str(row.get("중대오류", "-")).strip()
        is_crit = crit_val.startswith("🚨")

        if status_val.startswith("⚪") or "미수록" in status_val or "판매중지" in status_val:
            level = 4
            row_css = "background-color: #F2F4F4; color: #5D6D7E;"
        elif status_val.startswith("✅") or "완벽 일치" in status_val or "정상" in status_val:
            level = 1
            row_css = "background-color: #EAFAF1; color: #111111;"
        elif status_val.startswith("🟡") or "문구오류" in status_val or "확인필요" in status_val or "차이" in status_val:
            if is_crit or status_val.startswith("🔴"):
                level = 3
                row_css = "background-color: #FADBD8; color: #78281F;"
            else:
                level = 2
                row_css = "background-color: #FEF9E7; color: #9A7D0A;"
        elif is_crit or status_val.startswith("🔴") or "오류" in status_val or "불일치" in status_val or "오타" in status_val or "모순" in status_val:
            level = 3
            row_css = "background-color: #FADBD8; color: #78281F;"
        else:
            level = 0
            row_css = ""

        styles = [row_css] * len(row)
        baza_cmp_val = str(row.get("바자관시수 비교", "")).strip()
        has_baza_err = baza_cmp_val.startswith("🔴")
        sched_cmp_val = str(row.get("수업시간 비교", "")).strip()
        has_sched_err = sched_cmp_val.startswith("🔴")
        for idx, col in enumerate(row.index):
            if level == 1 and col in ("검수상태", "최종검수상태", "강좌명 일치여부", "바자관시수 비교", "수업시간 비교"):
                styles[idx] = "background-color: #EAFAF1; color: #1E8449; font-weight: bold;"
            elif level == 2 and col in ("검수상태", "최종검수상태", "강좌명 일치여부", "강좌명"):
                styles[idx] = "background-color: #F9E79F; color: #9A7D0A; font-weight: bold;"
            elif level == 3:
                if col in ("검수상태", "최종검수상태", "중대오류") or (is_crit and col == "중대오류"):
                    styles[idx] = "background-color: #F1948A; color: #78281F; font-weight: bold;"
                elif has_baza_err and col in ("RMS 바자관", "PDF 바자관", "바자관시수 비교"):
                    styles[idx] = "background-color: #F1948A; color: #78281F; font-weight: bold;"
                elif has_sched_err and col in ("RMS 수업시간", "PDF 수업시간", "수업시간 비교"):
                    styles[idx] = "background-color: #F1948A; color: #78281F; font-weight: bold;"
        return styles

    return df.style.apply(_apply_row_styles, axis=1)


def load_user_settings() -> Dict[str, Any]:
    settings = dict(DEFAULT_USER_SETTINGS)
    if USER_SETTINGS_PATH.exists():
        try:
            loaded = json.loads(USER_SETTINGS_PATH.read_text(encoding="utf-8-sig"))
            if isinstance(loaded, dict):
                settings.update(loaded)
        except Exception:
            pass
    return settings


def save_user_settings(settings: Dict[str, Any]) -> None:
    try:
        USER_SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
        USER_SETTINGS_PATH.write_text(
            json.dumps(settings, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def safe_get_hash(data_obj: Any) -> str:
    """
    데이터프레임 또는 객체의 상태를 기반으로 안전하게 8자리 해시를 생성합니다.
    (hashlib 미정의 오류 방지 및 예외 방어)
    """
    try:
        if data_obj is None:
            return "none"
        if isinstance(data_obj, pd.DataFrame):
            if data_obj.empty:
                return "empty"
            first_row_str = str(data_obj.iloc[0].to_dict()) if len(data_obj) > 0 else ""
            s = f"{len(data_obj)}_{data_obj.columns.tolist()}_{first_row_str}"
        else:
            s = str(data_obj)
        return hashlib.md5(s.encode("utf-8", errors="ignore")).hexdigest()[:8]
    except Exception:
        return "fallback_hash"


@st.cache_resource
def get_or_init_mapper() -> InstructorMapper:
    return InstructorMapper(CONFIG_PATH)


@st.cache_data(show_spinner=False, max_entries=20)
def parse_pdf_cached(
    _file_bytes: bytes,
    file_hash: str,
    file_name: str,
    target_ym: str = "2027-01",
) -> pd.DataFrame:
    """
    대용량 PDF 파일 바이트(_file_bytes)의 Streamlit 자체 해싱 부하를 100% 제거(인자명 앞 '_')하고
    경량 문자열 file_hash만 해시 키로 활용하여 0.00초 캐시 조회를 보장합니다.
    """
    return parse_syllabus_pdf(_file_bytes, target_ym=target_ym)


@st.cache_data(show_spinner=False, max_entries=20)
def parse_all_pdfs_cached(
    _files_data: List[Tuple[str, bytes]],
    files_hash: str,
    target_ym: str = "2027-01",
) -> pd.DataFrame:
    """
    다중/단일 PDF 파일 바이트 리스트(_files_data)에 대해 해싱 오버헤드를 완전 제거하고
    초고속 pypdf 엔진으로 병합된 DataFrame을 캐싱하여 반환합니다.
    """
    parsed_dfs = []
    for fname, fbytes in _files_data:
        df_part = parse_syllabus_pdf(fbytes, target_ym=target_ym)
        if df_part is not None and not df_part.empty:
            parsed_dfs.append(df_part)
    if parsed_dfs:
        return pd.concat(parsed_dfs, ignore_index=True)
    return pd.DataFrame()


@st.cache_data(show_spinner=False, max_entries=20)
def parse_pdf_by_md5_cached(
    _pdf_bytes: bytes,
    pdf_md5: str,
    target_ym: str = "2027-01",
) -> pd.DataFrame:
    """
    active_pdf_bytes의 MD5 해시(pdf_md5)를 기준으로 파싱 결과(parsed_pdf_courses)를 캐싱하여
    새로고침(F5) 시에도 재파싱 대기 없이 즉시 검수 및 출력 탭에 복원되도록 합니다.
    """
    if not _pdf_bytes or len(_pdf_bytes) == 0:
        return pd.DataFrame()
    return parse_syllabus_pdf(io.BytesIO(_pdf_bytes), target_ym=target_ym)


CACHE_VERSION_SALT = f"{APP_VERSION}_{BUILD_DATE.replace(' ', '_')}"


@st.cache_data(show_spinner=False, max_entries=20)
def parse_rms_cached(
    _file_bytes: bytes,
    file_hash: str,
    file_name: str,
    salt: str = CACHE_VERSION_SALT,
) -> pd.DataFrame:
    """
    RMS 엑셀 파일 바이트(_file_bytes)의 Streamlit 자체 해싱을 방지하고
    경량 file_hash만 키로 활용하여 즉시 캐시 반환합니다.
    """
    return parse_rms_xls(io.BytesIO(_file_bytes))


@st.cache_data(show_spinner=False, max_entries=20)
def run_crosscheck_cached(
    _rms_df: pd.DataFrame,
    _syllabus_pdf_df: Optional[pd.DataFrame],
    _mapper: InstructorMapper,
    _stopped_rms_df: Optional[pd.DataFrame],
    rms_hash: str,
    pdf_hash: str,
    target_ym: str,
    title_sim_threshold: float,
    max_char_threshold: int,
) -> Dict[str, Any]:
    """
    RMS ↔ PDF 대조 검수를 캐싱하여, 탭 이동이나 필터 조작 시 0.00초 만에 즉시 반환합니다.
    대용량 DataFrame 인자들은 '_'로 시작하여 Streamlit의 불필요한 해싱을 생략합니다.
    (PDF 업로드 시 외부 네트워크 호출 100% 차단, 순수 로컬 규칙만 실행)
    """
    return run_rms_pdf_crosscheck(
        rms_df=_rms_df,
        syllabus_pdf_df=_syllabus_pdf_df,
        mapper=_mapper,
        target_ym=target_ym,
        title_similarity_threshold=title_sim_threshold,
        max_char_threshold=max_char_threshold,
        gemini_api_key=None,
        stopped_rms_df=_stopped_rms_df,
    )


@st.cache_data(show_spinner=False, max_entries=10)
def export_crosscheck_to_excel_cached(
    _crosscheck_result: Dict[str, Any],
    cache_key: str,
    target_ym: str,
    snap_a: Optional[str] = None,
    snap_b: Optional[str] = None,
) -> bytes:
    """
    10개 서식 시트를 포함하는 무거운 엑셀 생성을 캐싱하여
    사용자가 화면을 조작하거나 리런될 때 openpyxl 연산 지연(0.8~1.5초)을 0.00초로 완전 제거합니다.
    """
    return export_crosscheck_to_excel(
        _crosscheck_result,
        target_ym=target_ym,
        snapshot_a_key=snap_a,
        snapshot_b_key=snap_b,
    )


@st.cache_data(show_spinner=False, max_entries=10)
def build_all_in_one_master_df_cached(
    _crosscheck_result: Dict[str, Any],
    cache_key: str,
    target_ym: str,
) -> pd.DataFrame:
    return build_all_in_one_master_df(_crosscheck_result, target_ym=target_ym)


@st.cache_data(show_spinner=False, max_entries=10)
def build_multi_section_report_tsv_cached(
    _crosscheck_result: Dict[str, Any],
    cache_key: str,
    target_ym: str,
    snap_a: Optional[str] = None,
    snap_b: Optional[str] = None,
) -> str:
    return build_multi_section_report_tsv(
        _crosscheck_result,
        target_ym=target_ym,
        snapshot_a_key=snap_a,
        snapshot_b_key=snap_b,
    )


@st.cache_data(show_spinner=False, max_entries=8)
def build_merged_pdf_cached(
    _pdf_bytes: bytes,
    _course_list: List[Dict[str, Any]],
    cache_key: str,
    copies: int = 1,
    collate_mode: str = "per_instructor",
    prevent_duplex_overlap: bool = True,
    include_exposure: bool = False,
) -> bytes:
    """선택 강좌·강사묶음·부수·정렬·양면여백 기준 통합 PDF 생성을 캐싱합니다."""
    return build_merged_pdf_for_courses(
        pdf_bytes=_pdf_bytes,
        course_list=_course_list,
        copies=copies,
        collate_mode=collate_mode,
        prevent_duplex_overlap=prevent_duplex_overlap,
        include_exposure=include_exposure,
    )


@st.cache_data(show_spinner=False, max_entries=8)
def build_individual_zip_cached(
    _pdf_bytes: bytes,
    _course_list: List[Dict[str, Any]],
    cache_key: str,
    copies: int = 1,
    repeat_in_file: bool = False,
    prevent_duplex_overlap: bool = True,
    include_exposure: bool = False,
) -> bytes:
    """강사별 스테이플 전용 개별 묶음 PDF (.zip) 생성을 캐싱합니다."""
    return build_instructor_staple_pdfs_zip(
        pdf_bytes=_pdf_bytes,
        course_list=_course_list,
        copies=copies,
        repeat_in_file=repeat_in_file,
        prevent_duplex_overlap=prevent_duplex_overlap,
        include_exposure=include_exposure,
    )


def normalize_grade_bucket(raw_grade: str, title: str = "") -> str:
    """강좌 학년 문자열을 표준 학년 그룹(고1, 고2, 고3·N수 등)으로 정규화합니다."""
    g = str(raw_grade or "").strip()
    t = str(title or "").strip()
    combined = f"{g} {t}"
    if "고1" in g or "[고1]" in t or g == "1":
        return "고1"
    if "고2" in g or "[고2]" in t or g == "2":
        return "고2"
    if any(tok in combined for tok in ("고3", "N수", "n수", "재수", "수능", "고3·N수", "고3/N수")):
        return "고3·N수"
    return g if g else "미지정"


def match_grade_filter(raw_grade: str, title: str, selected_grades: List[str]) -> bool:
    """학년별 필터(전체, 고1, 고2, 고3·N수 등 복수 선택 지원) 매칭 여부를 반환합니다."""
    if not selected_grades or "전체" in selected_grades:
        return True
    g = str(raw_grade or "").strip()
    t = str(title or "").strip()
    combined = f"{g} {t}"
    norm = normalize_grade_bucket(g, t)
    for sel in selected_grades:
        if sel == "고1" and ("고1" in combined or norm == "고1"):
            return True
        if sel == "고2" and ("고2" in combined or norm == "고2"):
            return True
        if sel == "고3·N수" and (
            any(tok in combined for tok in ("고3", "N수", "n수", "재수", "수능")) or norm == "고3·N수"
        ):
            return True
        if sel == norm or sel == g or (sel and sel in g):
            return True
    return False


def match_subject_filter(raw_subject: str, selected_subjects: List[str]) -> bool:
    """과목(영역)별 필터(전체, 국어, 수학, 영어, 사회탐구/통합사회, 과학탐구/통합과학, 논술 등) 매칭 여부를 반환합니다."""
    if not selected_subjects or "전체" in selected_subjects:
        return True
    s = str(raw_subject or "").strip()
    for sel in selected_subjects:
        if sel == s:
            return True
        if sel == "국어" and any(k in s for k in ("국어", "화작", "언매", "문학", "독서")):
            return True
        if sel == "수학" and "논술" not in s and any(
            k in s for k in ("수학", "미적", "기하", "확통", "수1", "수2", "수Ⅰ", "수Ⅱ", "대수")
        ):
            return True
        if sel == "영어" and "영어" in s:
            return True
        if sel == "사회탐구/통합사회" and any(
            k in s for k in ("사회", "사탐", "통사", "한국사", "윤리", "지리", "역사", "정치", "경제", "사문", "생윤", "윤사", "한지", "세지", "동아시아", "세계사")
        ):
            return True
        if sel == "과학탐구/통합과학" and any(
            k in s for k in ("과학", "과탐", "통과", "물리", "화학", "생명", "생물", "지구", "지학", "물1", "물2", "화1", "화2", "생1", "생2", "지1", "지2")
        ):
            return True
        if sel == "논술" and "논술" in s:
            return True
        if sel and sel in s:
            return True
    return False


mapper = get_or_init_mapper()
user_settings = load_user_settings()

# 세션 상태 초기화
if "rms_df_raw" not in st.session_state:
    st.session_state["rms_df_raw"] = None
if "active_pdf_bytes" not in st.session_state:
    st.session_state["active_pdf_bytes"] = None
if "active_pdf_name" not in st.session_state:
    st.session_state["active_pdf_name"] = ""
if "active_pdf_time" not in st.session_state:
    st.session_state["active_pdf_time"] = ""
if "active_pdf_md5" not in st.session_state:
    st.session_state["active_pdf_md5"] = ""
if "parsed_pdf_courses" not in st.session_state:
    st.session_state["parsed_pdf_courses"] = None
if "syllabus_pdf_df" not in st.session_state:
    st.session_state["syllabus_pdf_df"] = None
if "raw_pdf_bytes" not in st.session_state:
    st.session_state["raw_pdf_bytes"] = None
if "crosscheck_result" not in st.session_state:
    st.session_state["crosscheck_result"] = None
if "ai_titles_df" not in st.session_state:
    st.session_state["ai_titles_df"] = None
if "ai_single_suggestions" not in st.session_state:
    st.session_state["ai_single_suggestions"] = {}
if "uploader_reset_cnt" not in st.session_state:
    st.session_state["uploader_reset_cnt"] = 0

# -------------------------------------------------------------------------
# 상단 타이틀 배너
# -------------------------------------------------------------------------
st.markdown(
    f"""
    <div class="main-header">
        <h2>메가스터디 러셀 대치학원 — RMS ↔ 강의계획서 PDF 종합 검수 시스템</h2>
        <p>RMS 강좌목록 엑셀(.xls/.xlsx)과 강의계획서 PDF(.pdf) 7대 항목 정밀 검수 · 수강생/결제자수 누적 통계 · 15자 이내 초단축 AI 강의명 제안 <span style="background: rgba(255,255,255,0.22); border: 1px solid rgba(255,255,255,0.45); padding: 3px 10px; border-radius: 6px; font-size: 0.82rem; font-weight: 700; margin-left: 8px;">🚀 {APP_VERSION} ({BUILD_DATE} 최신 배포본)</span></p>
    </div>
    """,
    unsafe_allow_html=True,
)

# -------------------------------------------------------------------------
# 사이드바 설정 영역
# -------------------------------------------------------------------------
with st.sidebar:
    # 사내 내부망(LAN) 전용 접속 안내 (8504 고정)
    internal_ip = get_internal_ip()
    st.markdown(
        f"""
        <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:10px 12px; margin-bottom:12px;">
            <div style="font-weight:700; color:#1e293b; font-size:0.88rem; margin-bottom:4px;">🌐 사내 내부망(LAN) 접속 안내</div>
            <div style="font-size:0.82rem; color:#0f172a;">🖥️ <b>내 PC 접속:</b> <a href="http://localhost:8504" target="_blank">http://localhost:8504</a></div>
            <div style="font-size:0.82rem; color:#0f172a; margin-top:3px;">🏢 <b>사내 내부망 접속:</b> <a href="http://{internal_ip}:8504" target="_blank">http://{internal_ip}:8504</a><br><span style="font-size:0.75rem; color:#64748b;">(내 PC가 켜져 있는 동안 접속 가능)</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 실시간 배포 버전 및 릴리스 노트 카드
    release_items_html = "".join(f"<div style='margin-bottom:3px;'>• {r}</div>" for r in RELEASE_NOTES)
    st.markdown(
        f"""
        <div style="background:#eff6ff; border:1px solid #bfdbfe; border-radius:8px; padding:10px 12px; margin-bottom:14px;">
            <div style="font-weight:700; color:#1e40af; font-size:0.92rem; display:flex; justify-content:space-between; align-items:center;">
                <span>🚀 배포 버전: {APP_VERSION}</span>
                <span style="background:#2563eb; color:white; font-size:0.72rem; padding:1px 6px; border-radius:4px;">최신버전</span>
            </div>
            <div style="font-size:0.78rem; color:#3b82f6; margin-top:3px; font-weight:600;">📅 빌드 일시: {BUILD_DATE}</div>
            <div style="font-size:0.75rem; color:#475569; margin-top:6px; line-height:1.4;">
                {release_items_html}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.subheader("⚙️ 시스템 및 검수 설정")

    # 영구 파일 보관소 (구글 드라이브 데스크톱 폴더 자동 탐색·영구 고정)
    detected_default_storage = get_default_storage_path()
    saved_storage_dir = (user_settings.get("storage_dir") or "").strip()
    local_fallback_str = str(PROJECT_ROOT / "persistent_storage")
    is_saved_local_fallback = bool(saved_storage_dir) and (
        os.path.normcase(os.path.abspath(saved_storage_dir))
        == os.path.normcase(os.path.abspath(local_fallback_str))
    )
    if (not saved_storage_dir or is_saved_local_fallback) and is_google_drive_path(detected_default_storage):
        default_storage_val = str(detected_default_storage)
        if user_settings.get("storage_dir") != default_storage_val:
            user_settings["storage_dir"] = default_storage_val
            save_user_settings(user_settings)
    else:
        default_storage_val = saved_storage_dir or str(detected_default_storage)

    storage_dir_input = st.text_input(
        "📂 파일 자동 보관 경로 (구글 드라이브 데스크톱 폴더 지정 가능)",
        value=default_storage_val,
        help="업로드된 엑셀·PDF 원본 파일과 메타데이터를 영구 저장하는 경로입니다. 데스크톱용 Google 드라이브 폴더가 감지되면 자동으로 영구 고정됩니다.",
    )
    if storage_dir_input != user_settings.get("storage_dir", ""):
        user_settings["storage_dir"] = storage_dir_input
        save_user_settings(user_settings)

    active_storage_dir = resolve_storage_dir(storage_dir_input)
    is_gdrive_active = is_google_drive_path(active_storage_dir)
    storage_icon = "☁️" if is_gdrive_active else "💾"
    storage_status_label = "자동 보관 경로 (Google 드라이브 연동)" if is_gdrive_active else "로컬 보관 경로 (Google 드라이브 미감지)"
    st.caption(f"{storage_icon} **{storage_status_label}:** `{active_storage_dir}`")
    sidebar_file_time_placeholder = st.empty()

    # Gemini API 키 설정
    existing_key = user_settings.get("gemini_api_key", "") or get_gemini_api_key() or ""
    gemini_key_input = st.text_input(
        "🔑 Gemini API Key (Gemini 3.8 초단축 AI 카피라이팅)",
        value=existing_key,
        type="password",
        help="Google AI Studio에서 발급받은 Gemini API 키를 입력하면 최신 Gemini 3.8 초단축 리브랜딩이 활성화됩니다.",
    )
    if gemini_key_input != user_settings.get("gemini_api_key", ""):
        user_settings["gemini_api_key"] = gemini_key_input
        save_user_settings(user_settings)

    if gemini_key_input:
        st.caption("🟢 **Gemini 3.8 (High-Impact Copywriting Engine) 연결 준비 완료**")
    else:
        st.caption("🟡 **내장 대치동 초단축 규칙 엔진(Fallback) 가동 중**")

    st.markdown("---")
    st.subheader("✍️ 문장 검수 옵션")
    max_char_threshold = st.slider(
        "긴 문장 감지 기준 (글자 수)",
        min_value=40,
        max_value=100,
        value=int(user_settings.get("max_char_threshold", 55)),
        step=5,
        help="PDF 내 강의특징 문장이 이 글자 수를 초과하면 간결한 문장형/개조식 축약안을 제시합니다.",
    )
    if max_char_threshold != user_settings.get("max_char_threshold", 55):
        user_settings["max_char_threshold"] = max_char_threshold
        save_user_settings(user_settings)

    target_ym_input = st.text_input(
        "📅 검수 기준 연월 (YYYY-MM)",
        value=user_settings.get("target_ym", "2027-01"),
        help="RMS 개강일 및 PDF 진도표 첫날의 연월 기준입니다.",
    )
    if target_ym_input != user_settings.get("target_ym", "2027-01"):
        user_settings["target_ym"] = target_ym_input
        save_user_settings(user_settings)

# -------------------------------------------------------------------------
# 원스톱 드롭존: 최상단 2열 파일 업로더
# -------------------------------------------------------------------------
st.markdown("#### 📂 1. 데이터 파일 업로드 (RMS 강좌정보 엑셀 & 강의계획서 PDF)")
col_upload_rms, col_upload_pdf = st.columns(2)
_reset_cnt = st.session_state["uploader_reset_cnt"]

with col_upload_rms:
    uploaded_rms_files = st.file_uploader(
        "📋 **1. RMS 강좌정보 엑셀 업로드** (`.xls`, `.xlsx` 다중 지원)",
        type=["xls", "xlsx"],
        accept_multiple_files=True,
        help="메가스터디 RMS에서 다운로드한 강좌목록 엑셀 파일입니다. 업로드 시 영구 보관소에 자동 저장됩니다.",
        key=f"uploader_rms_files_{_reset_cnt}",
    )

with col_upload_pdf:
    uploaded_pdf_files = st.file_uploader(
        "📄 **2. 강의계획서 PDF 업로드** (`.pdf` 다중 지원)",
        type=["pdf"],
        accept_multiple_files=True,
        help="브로슈어 제작용 단일 통합 PDF 또는 강사별 개별 PDF 파일들을 동시에 업로드할 수 있습니다.",
        key=f"uploader_pdf_files_{_reset_cnt}",
    )

# -------------------------------------------------------------------------
# 상단 컨트롤 바: [📅 검수 기준 연월 확인] & [☑️ 판매중지 강좌 제외]
# -------------------------------------------------------------------------
col_snap_cfg, col_toggle = st.columns([1.2, 2.3])

# RMS 엑셀 파일명에서 기준 연월 선감지
detected_default_snap = "2027-01-20"
if uploaded_rms_files:
    first_f = uploaded_rms_files[0]
    detected_default_snap = detect_snapshot_date_from_filename(first_f.name, fallback_ym=user_settings.get("target_ym", "2027-01"))

current_snapshot_key = normalize_snapshot_key(detected_default_snap)
st.session_state["custom_snapshot_date"] = current_snapshot_key

with col_snap_cfg:
    st.markdown(f"📅 **검수 대상 연월:** `{current_snapshot_key[:7]}`")
    st.caption("RMS 파일명 기반 자동 감지")

with col_toggle:
    exclude_stopped = st.checkbox(
        "판매중지 강좌 제외 (체크 시 '판매 중' 강좌만 검수 / 체크 해제 시 '판매중지' 포함 전체 강좌 검수)",
        value=False,
        help="체크 시 RMS 엑셀의 '판매' 컬럼이 '판매'인 유효 강좌만 집계하고, '판매중지' 강좌는 제외합니다. (사전 검수 시에는 체크를 해제하세요)",
        key="exclude_stopped_checkbox",
    )

# -------------------------------------------------------------------------
# RMS 파일 파싱 및 영구 보관 처리
# -------------------------------------------------------------------------
raw_rms_df = None
selected_rms_ym = user_settings.get("target_ym", "2027-01")

if uploaded_rms_files:
    if len(uploaded_rms_files) == 1:
        f = uploaded_rms_files[0]
        try:
            f_bytes = f.getvalue()
            f_hash = f"{f.name}_{len(f_bytes)}"
            raw_rms_df = parse_rms_cached(_file_bytes=f_bytes, file_hash=f_hash, file_name=f.name)
            detected_ym = detect_dominant_year_month(raw_rms_df, default_ym=selected_rms_ym)
            selected_rms_ym = detected_ym
            st.session_state["rms_df_raw"] = raw_rms_df
            st.session_state["selected_rms_ym"] = selected_rms_ym
            st.session_state["rms_file_hash"] = f_hash
            # 영구 보관소 자동 저장
            if f_hash != st.session_state.get("last_saved_rms_hash"):
                meta_info = save_stored_file(active_storage_dir, "rms", f.name, f_bytes)
                st.session_state["last_saved_rms_hash"] = f_hash
                st.session_state["rms_filename"] = meta_info.get("original_filename", f.name)
                st.session_state["rms_uploaded_at"] = meta_info.get("uploaded_at", "")
            # 매월 20일 기준 스냅샷 DB에 자동 등록/업데이트
            upsert_snapshot_data(raw_rms_df, current_snapshot_key, filter_stopped=exclude_stopped)
            st.session_state["active_snapshot_key"] = current_snapshot_key
        except Exception as e:
            st.error(f"❌ RMS 엑셀 파싱 중 오류가 발생했습니다: {e}")
    else:
        file_map: Dict[str, Any] = {}
        combined_hash_parts = []
        for f in uploaded_rms_files:
            try:
                f_bytes = f.getvalue()
                f_hash = f"{f.name}_{len(f_bytes)}"
                combined_hash_parts.append(f_hash)
                parsed = parse_rms_cached(_file_bytes=f_bytes, file_hash=f_hash, file_name=f.name)
                ym_found = detect_dominant_year_month(parsed, default_ym="2027-01")
                f_snap = detect_snapshot_date_from_filename(f.name, fallback_ym=ym_found)
                file_map[f"{f.name} ({format_snapshot_label(f_snap)})"] = (parsed, f_snap, ym_found, f.name, f_bytes, f_hash)
                # 각 파일별 매월 20일 스냅샷 DB에 자동 등록
                upsert_snapshot_data(parsed, f_snap, filter_stopped=exclude_stopped)
            except Exception as e:
                st.warning(f"⚠️ '{f.name}' 파싱 실패: {e}")

        if file_map:
            st.success(f"🎉 **총 {len(file_map)}개의 RMS 수업목록 파일이 성공적으로 로드되었습니다.**")
            selected_name = st.selectbox(
                "현재 검수 및 대시보드 기준으로 볼 RMS 파일을 선택하세요:",
                options=list(file_map.keys()),
                index=0,
            )
            raw_rms_df, cur_snap, cur_ym, sel_fname, sel_fbytes, sel_fhash = file_map[selected_name]
            st.session_state["rms_df_raw"] = raw_rms_df
            selected_rms_ym = cur_ym
            st.session_state["selected_rms_ym"] = selected_rms_ym
            st.session_state["active_snapshot_key"] = cur_snap
            st.session_state["rms_file_hash"] = "_".join(combined_hash_parts)
            if sel_fhash != st.session_state.get("last_saved_rms_hash"):
                meta_info = save_stored_file(active_storage_dir, "rms", sel_fname, sel_fbytes)
                st.session_state["last_saved_rms_hash"] = sel_fhash
                st.session_state["rms_filename"] = meta_info.get("original_filename", sel_fname)
                st.session_state["rms_uploaded_at"] = meta_info.get("uploaded_at", "")
elif st.session_state.get("rms_df_raw") is not None:
    raw_rms_df = st.session_state["rms_df_raw"]
    selected_rms_ym = st.session_state.get("selected_rms_ym", selected_rms_ym)
else:
    # 영구 보관소에서 최신 RMS 엑셀 자동 로드
    stored_rms = load_stored_file(active_storage_dir, "rms")
    if stored_rms is not None:
        s_name, s_bytes, s_time = stored_rms
        try:
            s_hash = f"{s_name}_{len(s_bytes)}"
            raw_rms_df = parse_rms_cached(_file_bytes=s_bytes, file_hash=s_hash, file_name=s_name)
            detected_ym = detect_dominant_year_month(raw_rms_df, default_ym=selected_rms_ym)
            selected_rms_ym = detected_ym
            st.session_state["rms_df_raw"] = raw_rms_df
            st.session_state["selected_rms_ym"] = selected_rms_ym
            st.session_state["rms_file_hash"] = s_hash
            st.session_state["last_saved_rms_hash"] = s_hash
            st.session_state["rms_filename"] = s_name
            st.session_state["rms_uploaded_at"] = s_time
            f_snap = detect_snapshot_date_from_filename(s_name, fallback_ym=selected_rms_ym)
            upsert_snapshot_data(raw_rms_df, f_snap, filter_stopped=exclude_stopped)
            st.session_state["active_snapshot_key"] = f_snap
        except Exception as e:
            st.warning(f"⚠️ 보관된 RMS 파일 자동 로드 중 오류: {e}")

# -------------------------------------------------------------------------
# PDF 파일 파싱, 영구 보관 저장(latest_pdf.pdf) 및 F5 새로고침 자동 로드 일원화
# -------------------------------------------------------------------------
pdf_upload_list = (
    uploaded_pdf_files
    if isinstance(uploaded_pdf_files, list)
    else ([uploaded_pdf_files] if uploaded_pdf_files is not None else [])
)

active_pdf_bytes: Optional[bytes] = None
active_pdf_name: str = ""
active_pdf_time: str = ""
active_pdf_md5: str = ""
parsed_pdf_courses: Optional[pd.DataFrame] = None
syllabus_pdf_df: Optional[pd.DataFrame] = None
pdf_files_hash: str = "none"

if not pdf_upload_list:
    # 새로고침(F5) 또는 업로더가 비어 있는 경우(None 또는 []) -> 세션 캐시 또는 영구 보관소에서 즉시 복원
    session_pdf_bytes = st.session_state.get("active_pdf_bytes") or st.session_state.get("raw_pdf_bytes")
    if isinstance(session_pdf_bytes, (bytes, bytearray)) and len(session_pdf_bytes) > 0:
        active_pdf_bytes = bytes(session_pdf_bytes)
        active_pdf_name = st.session_state.get("active_pdf_name") or st.session_state.get("pdf_filename") or "latest_pdf.pdf"
        active_pdf_time = st.session_state.get("active_pdf_time") or st.session_state.get("pdf_uploaded_at") or "-"
        active_pdf_md5 = st.session_state.get("active_pdf_md5") or hashlib.md5(active_pdf_bytes).hexdigest()
        expected_sig = f"{active_pdf_md5}_{selected_rms_ym}"
        if (
            st.session_state.get("parsed_pdf_courses") is not None
            and st.session_state.get("parsed_pdf_cache_sig") == expected_sig
        ):
            parsed_pdf_courses = st.session_state["parsed_pdf_courses"]
        else:
            parsed_pdf_courses = parse_pdf_by_md5_cached(
                _pdf_bytes=active_pdf_bytes,
                pdf_md5=active_pdf_md5,
                target_ym=selected_rms_ym,
            )
    else:
        stored_pdf = load_stored_file(active_storage_dir, "pdf")
        if stored_pdf is not None:
            p_name, p_bytes, p_time = stored_pdf
            if p_bytes and len(p_bytes) > 0:
                try:
                    active_pdf_bytes = p_bytes
                    active_pdf_name = p_name
                    active_pdf_time = p_time
                    active_pdf_md5 = hashlib.md5(active_pdf_bytes).hexdigest()
                    parsed_pdf_courses = parse_pdf_by_md5_cached(
                        _pdf_bytes=active_pdf_bytes,
                        pdf_md5=active_pdf_md5,
                        target_ym=selected_rms_ym,
                    )
                    st.session_state["last_saved_pdf_md5"] = active_pdf_md5
                except Exception as e:
                    st.warning(f"⚠️ 보관된 PDF 파일 자동 로드 중 오류: {e}")
else:
    # 신규 PDF 업로드(단일 또는 다중): 반드시 getvalue()만 사용하여 0바이트 포인터 소진 원천 방지
    try:
        raw_pdf_data: List[Tuple[str, bytes]] = []
        for f in pdf_upload_list:
            fb = f.getvalue()
            if fb and len(fb) > 0:
                raw_pdf_data.append((f.name, fb))

        if not raw_pdf_data:
            st.error("❌ 업로드된 PDF 파일의 크기가 0 byte입니다. 올바른 PDF 파일을 선택해 주세요.")
        else:
            merged_pdf_name, merged_pdf_bytes = merge_pdf_bytes_list(raw_pdf_data)
            if not merged_pdf_bytes or len(merged_pdf_bytes) == 0:
                st.error("❌ 업로드된 PDF에서 유효한 페이지를 읽을 수 없습니다 (0 byte).")
            else:
                active_pdf_bytes = merged_pdf_bytes
                active_pdf_md5 = hashlib.md5(active_pdf_bytes).hexdigest()
                if (
                    active_pdf_md5 != st.session_state.get("last_saved_pdf_md5")
                    or not (active_storage_dir / "latest_pdf.pdf").exists()
                ):
                    meta_pdf = save_stored_file(
                        active_storage_dir,
                        "pdf",
                        merged_pdf_name,
                        active_pdf_bytes,
                    )
                    st.session_state["last_saved_pdf_md5"] = active_pdf_md5
                    active_pdf_name = meta_pdf.get("original_filename", merged_pdf_name)
                    active_pdf_time = meta_pdf.get("uploaded_at", "")
                else:
                    active_pdf_name = st.session_state.get("active_pdf_name") or merged_pdf_name
                    active_pdf_time = st.session_state.get("active_pdf_time") or ""

                parsed_pdf_courses = parse_pdf_by_md5_cached(
                    _pdf_bytes=active_pdf_bytes,
                    pdf_md5=active_pdf_md5,
                    target_ym=selected_rms_ym,
                )
    except Exception as e:
        st.error(f"❌ PDF 파싱 또는 영구 보관 저장 중 오류가 발생했습니다: {e}")

# 통합 변수(active_pdf_bytes / active_pdf_name / active_pdf_time / parsed_pdf_courses) 세션 동기화
if active_pdf_bytes and len(active_pdf_bytes) > 0:
    if parsed_pdf_courses is None and st.session_state.get("syllabus_pdf_df") is not None:
        parsed_pdf_courses = st.session_state["syllabus_pdf_df"]
    syllabus_pdf_df = parsed_pdf_courses
    pdf_files_hash = f"{active_pdf_md5}_{selected_rms_ym}"
    st.session_state["active_pdf_bytes"] = active_pdf_bytes
    st.session_state["active_pdf_name"] = active_pdf_name
    st.session_state["active_pdf_time"] = active_pdf_time
    st.session_state["active_pdf_md5"] = active_pdf_md5
    st.session_state["parsed_pdf_courses"] = parsed_pdf_courses
    st.session_state["parsed_pdf_cache_sig"] = pdf_files_hash
    # 하위 호환 키 동기화
    st.session_state["raw_pdf_bytes"] = active_pdf_bytes
    st.session_state["syllabus_pdf_df"] = parsed_pdf_courses
    st.session_state["pdf_files_hash"] = pdf_files_hash
    st.session_state["pdf_filename"] = active_pdf_name
    st.session_state["pdf_uploaded_at"] = active_pdf_time

# -------------------------------------------------------------------------
# 누적 스냅샷 DB 구글 드라이브 자동 동기화 & 상단 적용 파일 배너 상시 표시
# -------------------------------------------------------------------------
if raw_rms_df is not None and is_google_drive_path(active_storage_dir):
    _hist_sync_key = f"{st.session_state.get('rms_file_hash', 'none')}_{active_storage_dir}"
    if st.session_state.get("last_hist_sync_key") != _hist_sync_key:
        migrate_local_files_to_storage(active_storage_dir)
        st.session_state["last_hist_sync_key"] = _hist_sync_key

cur_rms_name = st.session_state.get("rms_filename") or "미등록"
cur_rms_time = st.session_state.get("rms_uploaded_at") or "-"
cur_pdf_name = active_pdf_name or st.session_state.get("active_pdf_name") or st.session_state.get("pdf_filename") or "미등록"
cur_pdf_time = active_pdf_time or st.session_state.get("active_pdf_time") or st.session_state.get("pdf_uploaded_at") or "-"

rms_disp_str = f"{cur_rms_name} (업로드: {cur_rms_time})" if cur_rms_name != "미등록" else "미등록 (업로드 필요)"
pdf_disp_str = f"{cur_pdf_name} (업로드: {cur_pdf_time})" if cur_pdf_name != "미등록" else "미등록 (업로드 필요)"
storage_badge_icon = "☁️" if is_google_drive_path(active_storage_dir) else "💾"

sidebar_file_time_placeholder.markdown(
    f"""
    <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:6px; padding:7px 9px; font-size:0.76rem; color:#334155; margin-bottom:8px; line-height:1.45;">
        <div><b>📊 RMS 업로드:</b> {cur_rms_time}</div>
        <div><b>📄 PDF 업로드:</b> {cur_pdf_time}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

col_banner, col_clear_btn = st.columns([5.2, 1.3])
with col_banner:
    st.markdown(
        f"""
        <div style="background:#f1f5f9; border:1px solid #cbd5e1; border-radius:8px; padding:10px 14px; font-size:0.86rem; color:#1e293b; font-weight:600; margin-bottom:0.5rem; line-height:1.55;">
            <div>📌 <b>[현재 적용 파일]</b> 📊 RMS 엑셀: <span style="color:#1d4ed8;">{rms_disp_str}</span> &nbsp;|&nbsp; 📄 강의계획서 PDF: <span style="color:#0f766e;">{pdf_disp_str}</span></div>
            <div style="margin-top:4px; font-size:0.82rem; color:#334155;">{storage_badge_icon} <b>자동 보관 경로:</b> <code style="background:#e2e8f0; padding:1px 6px; border-radius:4px; color:#0f172a;">{active_storage_dir}</code></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with col_clear_btn:
    if st.button("🗑️ 보관 파일 초기화", use_container_width=True, help="저장된 RMS 엑셀과 강의계획서 PDF 원본 및 메타데이터를 삭제합니다."):
        clear_storage(active_storage_dir)
        for k in (
            "rms_df_raw",
            "active_pdf_bytes",
            "active_pdf_name",
            "active_pdf_time",
            "active_pdf_md5",
            "parsed_pdf_courses",
            "parsed_pdf_cache_sig",
            "syllabus_pdf_df",
            "raw_pdf_bytes",
            "crosscheck_result",
            "rms_filename",
            "rms_uploaded_at",
            "pdf_filename",
            "pdf_uploaded_at",
            "last_saved_rms_hash",
            "last_saved_pdf_hash",
            "last_saved_pdf_md5",
            "rms_file_hash",
            "pdf_files_hash",
        ):
            st.session_state.pop(k, None)
        st.session_state["uploader_reset_cnt"] += 1
        st.rerun()

# -------------------------------------------------------------------------
# 판매중지 필터 적용 및 요약 배너 생성
# -------------------------------------------------------------------------
active_rms_df = None
stopped_rms_df = pd.DataFrame()
rms_summary = extract_rms_summary(None)

if raw_rms_df is not None:
    active_rms_df, stopped_rms_df = filter_rms_active_courses(raw_rms_df, exclude_stopped=exclude_stopped)
    rms_summary = extract_rms_summary(
        active_rms_df,
        total_raw_count=len(raw_rms_df),
        stopped_count=len(stopped_rms_df) if exclude_stopped else 0,
    )

    # 상단 요약 배너 표시
    st.markdown(
        f"""
        <div class="rms-headline-banner">
            <span class="rms-headline-title">{rms_summary["headline_banner"]}</span>
            <span style="font-size: 0.85rem; color: #166534; font-weight: 600;">
                기준 연월: {selected_rms_ym} | 필터: {'판매중지 강좌 제외 (판매 중 강좌만)' if exclude_stopped else '전체 강좌 포함 (판매중지 강좌 포함 검수)'}
            </span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 5대 핵심 KPI 메트릭 카드
    kpi_col1, kpi_col2, kpi_col3, kpi_col4, kpi_col5 = st.columns(5)
    with kpi_col1:
        if exclude_stopped:
            st.metric(
                label="유효 강좌수",
                value=f"{rms_summary['total_courses']}건",
                delta=f"판매중지 {len(stopped_rms_df)}건 제외" if len(stopped_rms_df) > 0 else None,
                delta_color="inverse",
            )
        else:
            st.metric(
                label="전체 강좌수",
                value=f"{rms_summary['total_courses']}건",
                delta=f"판매중지 {len(stopped_rms_df)}건 포함" if len(stopped_rms_df) > 0 else "전체 포함",
                delta_color="normal",
            )
    with kpi_col2:
        st.metric(
            label="총 수강생수",
            value=f"{rms_summary['total_students']:,}명",
            delta="가등록 포함",
        )
    with kpi_col3:
        st.metric(
            label="결제완료 인원",
            value=f"{rms_summary['paid_students']:,}명",
            delta=f"완납·분납 {rms_summary.get('installment_students', 0):,}명",
        )
    with kpi_col4:
        st.metric(
            label="미결제 가등록",
            value=f"{rms_summary['unpaid_students']:,}명",
            delta="결제 대기",
            delta_color="inverse",
        )
    with kpi_col5:
        st.metric(
            label="수강생 결제율",
            value=f"{rms_summary['payment_rate']}%",
            delta="결제완료/가등록",
        )

# -------------------------------------------------------------------------
# 교차 검수 실행 (캐싱 적용: 탭 이동/필터 조작 시 0.00초 즉시 반환)
# -------------------------------------------------------------------------
crosscheck_result = None
if active_rms_df is not None:
    rms_hash_key = f"{CACHE_VERSION_SALT}_{st.session_state.get('rms_file_hash', 'raw')}_{exclude_stopped}_{len(active_rms_df)}_{len(stopped_rms_df)}"
    pdf_hash_key = f"{CACHE_VERSION_SALT}_{pdf_files_hash}_{selected_rms_ym}_{len(syllabus_pdf_df) if syllabus_pdf_df is not None else 0}"

    raw_cross = run_crosscheck_cached(
        _rms_df=active_rms_df,
        _syllabus_pdf_df=syllabus_pdf_df,
        _mapper=mapper,
        _stopped_rms_df=stopped_rms_df if exclude_stopped else pd.DataFrame(),
        rms_hash=rms_hash_key,
        pdf_hash=pdf_hash_key,
        target_ym=selected_rms_ym,
        title_sim_threshold=float(user_settings.get("title_sim_threshold", 55)),
        max_char_threshold=int(max_char_threshold),
    )
    crosscheck_result = dict(raw_cross)
    crosscheck_result["stopped_rms_df"] = stopped_rms_df
    crosscheck_result["rms_df"] = active_rms_df
    if "raw_rms_df" in locals() and raw_rms_df is not None:
        crosscheck_result["raw_rms_df"] = raw_rms_df
    # AI 강의명 추천 데이터프레임이 세션에 있으면 병합
    if st.session_state.get("ai_titles_df") is not None:
        crosscheck_result["ai_titles_df"] = st.session_state["ai_titles_df"]
    # 세션에 커스텀 맞춤법 검사 결과가 있으면 병합
    if st.session_state.get("custom_spelling_df") is not None:
        crosscheck_result["spelling_df"] = st.session_state["custom_spelling_df"]
    st.session_state["crosscheck_result"] = crosscheck_result

# =========================================================================
# 상단 통합 결과지 다운로드 & 구글 시트(Google Sheets) 원스톱 내보내기 액션 바
# =========================================================================
if crosscheck_result is not None:
    st.markdown("#### 📥 2. 통합 결과지 다운로드 & 🌐 구글 시트(Google Sheets) 원스톱 내보내기")
    st.caption("기존 엑셀(.xlsx) 파일 다운로드뿐만 아니라, 모든 통계·검수·맞춤법·강의명 정보를 구글 시트로 즉시 전송하거나 복사할 수 있습니다.")

    snap_a = st.session_state.get("selected_snapshot_a", None)
    snap_b = st.session_state.get("selected_snapshot_b", None)
    ai_df_state = st.session_state.get("ai_titles_df")
    ai_hash = safe_get_hash(ai_df_state)

    sp_df_state = st.session_state.get("custom_spelling_df")
    sp_hash = safe_get_hash(sp_df_state)

    export_cache_key = f"{CACHE_VERSION_SALT}_{rms_hash_key}_{pdf_hash_key}_{selected_rms_ym}_{snap_a}_{snap_b}_{ai_hash}_{sp_hash}"

    # 1. 올인원 마스터 DataFrame 및 전체 TSV 준비 (캐싱 적용: 0.00초)
    all_in_one_master_df = build_all_in_one_master_df_cached(
        _crosscheck_result=crosscheck_result,
        cache_key=export_cache_key,
        target_ym=selected_rms_ym,
    )
    multi_sec_tsv = build_multi_section_report_tsv_cached(
        _crosscheck_result=crosscheck_result,
        cache_key=export_cache_key,
        target_ym=selected_rms_ym,
        snap_a=snap_a,
        snap_b=snap_b,
    )

    # 복사 대상 선택 라디오 (버튼 2와 연동)
    copy_target_opt = st.radio(
        "구글 시트 복사 대상 선택:",
        options=[
            "📋 전체 리포트 한 번에 복사 (Multi-Section TSV)",
            "📊 올인원 마스터 표만 복사 (강좌별 가로 완전 병합)",
            "📈 강사별 20일 비교 통계만 복사",
            "✍️ 맞춤법·문장축약 상세내역만 복사",
        ],
        horizontal=True,
        key="radio_copy_target_opt",
    )

    # 선택된 복사 텍스트 결정
    if copy_target_opt.startswith("📊"):
        selected_copy_tsv = all_in_one_master_df.to_csv(index=False, sep="\t")
    elif copy_target_opt.startswith("📈"):
        comp_snap_res = compare_two_snapshots(snap_a, snap_b)
        selected_copy_tsv = comp_snap_res.get("comparison_df", pd.DataFrame()).to_csv(index=False, sep="\t")
    elif copy_target_opt.startswith("✍️"):
        sp_df = crosscheck_result.get("spelling_df", pd.DataFrame())
        selected_copy_tsv = sp_df.to_csv(index=False, sep="\t")
    else:
        selected_copy_tsv = multi_sec_tsv

    # 4열 액션 바
    col_btn_excel, col_btn_js_copy, col_btn_csv, col_btn_tsv = st.columns([1.35, 1.85, 1.35, 1.05])

    # 버튼 1: 기존 엑셀 다운로드 (지연 연산 캐싱 적용으로 0.00초 즉시 제공)
    with col_btn_excel:
        excel_bytes = export_crosscheck_to_excel_cached(
            _crosscheck_result=crosscheck_result,
            cache_key=export_cache_key,
            target_ym=selected_rms_ym,
            snap_a=snap_a,
            snap_b=snap_b,
        )
        st.download_button(
            label="📥 **통합 결과지 엑셀 (.xlsx)**",
            data=excel_bytes,
            file_name=f"러셀대치_강의계획서_정밀검수결과지_{selected_rms_ym}_{datetime.now().strftime('%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            help="Sheet 0(올인원)부터 Sheet 9까지 모든 서식이 포함된 엑셀입니다. 구글 시트에 그대로 업로드해도 완벽 호환됩니다.",
        )

    # 버튼 2: JavaScript 브라우저 클립보드 복사 & sheets.new 자동 오픈
    with col_btn_js_copy:
        render_google_sheets_copy_button(
            tsv_text=selected_copy_tsv,
            button_label="🚀 모든 정보 복사 & 새 구글 시트 열기",
            height=52,
        )

    # 버튼 3: 구글 시트용 CSV / ZIP 패키지 다운로드
    with col_btn_csv:
        with st.popover("📊 **구글시트 CSV/ZIP 다운로드**", use_container_width=True):
            st.markdown("##### 📊 구글 시트 전용 CSV 다운로드 (UTF-8-SIG)")
            st.caption("구글 시트 '파일 ➔ 가져오기'에서 한글 깨짐 없이 바로 열립니다.")

            csv_master_bytes = export_all_in_one_csv_bytes(all_in_one_master_df)
            st.download_button(
                label="📄 **올인원 마스터 CSV (.csv)**",
                data=csv_master_bytes,
                file_name=f"러셀대치_올인원_전체통합마스터_{selected_rms_ym}.csv",
                mime="text/csv",
                use_container_width=True,
            )

            zip_all_bytes = export_all_sheets_zip_bytes(
                crosscheck_result,
                target_ym=selected_rms_ym,
                snapshot_a_key=snap_a,
                snapshot_b_key=snap_b,
            )
            st.download_button(
                label="🗂️ **전체 시트 CSV 압축파일 (.zip)**",
                data=zip_all_bytes,
                file_name=f"러셀대치_전체시트_CSV_패키지_{selected_rms_ym}.zip",
                mime="application/zip",
                use_container_width=True,
            )

    # 버튼 4: 기존 TSV 수동 복사 팝오버 (호환성 유지)
    with col_btn_tsv:
        with st.popover("📋 **TSV 텍스트**", use_container_width=True):
            st.caption("텍스트를 직접 복사할 수 있습니다:")
            st.text_area("Multi-Section TSV", value=selected_copy_tsv, height=180)
            st.link_button("🌐 sheets.new (새 시트 열기)", "https://sheets.new")

    # 웹앱 연동: 내 구글 시트 URL에 모든 탭 직접 꽂아넣기 (Apps Script 웹앱 연동)
    with st.expander("☁️ 내 구글 시트 URL에 모든 탭 직접 꽂아넣기 (JSON 키 불필요)", expanded=False):
        st.markdown(
            """
            **💡 구글 시트 웹앱(Apps Script) 연동 안내:**
            1. 데이터를 전송받을 구글 스프레드시트를 엽니다.
            2. 상단 메뉴 **[확장 프로그램] ➔ [Apps Script]**를 클릭합니다.
            3. 아래 코드를 붙여넣고 상단 **[배포] ➔ [새 배포] ➔ 유형: [웹 앱]**을 선택합니다.
               - *액세스 권한이 있는 사용자:* **모든 사용자(Anyone)**로 설정 후 배포합니다.
            4. 생성된 **웹 앱 URL**을 아래 입력란에 넣고 **[🚀 내 구글 시트에 전송]**을 누르면 끝!
            """
        )
        st.code(APPS_SCRIPT_SAMPLE_CODE, language="javascript")

        col_gs_url, col_gs_btn = st.columns([3.5, 1.5])
        with col_gs_url:
            user_webhook_url = st.text_input(
                "구글 Apps Script 웹앱 URL (https://script.google.com/macros/s/...):",
                value=user_settings.get("export_sheet_url", ""),
                placeholder="https://script.google.com/macros/s/AKfycb.../exec",
                key="input_gs_webhook_url",
            )
        with col_gs_btn:
            st.write("")
            st.write("")
            btn_push_gs = st.button("🚀 **내 구글 시트에 전송**", type="primary", use_container_width=True)

        if btn_push_gs:
            if not user_webhook_url.strip():
                st.warning("⚠️ 구글 Apps Script 웹앱 URL을 먼저 입력해 주세요.")
            else:
                user_settings["export_sheet_url"] = user_webhook_url.strip()
                save_user_settings(user_settings)
                with st.spinner("☁️ 구글 시트로 올인원 마스터 및 전 탭 데이터를 전송 중입니다..."):
                    ok_push, msg_push = send_all_tabs_to_apps_script(
                        webhook_url=user_webhook_url.strip(),
                        crosscheck_result=crosscheck_result,
                        target_ym=selected_rms_ym,
                        snapshot_a_key=snap_a,
                        snapshot_b_key=snap_b,
                    )
                    if ok_push:
                        st.success(f"🎉 {msg_push}")
                    else:
                        st.error(f"❌ {msg_push}")

st.markdown("---")

# -------------------------------------------------------------------------
# 6대 핵심 탭 인터페이스 구성
# -------------------------------------------------------------------------
tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "🔍 Tab 1: 엑셀 vs PDF 강의계획서 정밀 검수",
        "🖨️ Tab 2: 강의계획서 개별/일괄 출력",
        "🗓️ Tab 3: 한눈에 보기 자동생성 (중철·시간표 & 정밀검수)",
        "✍️ Tab 4: 맞춤법 검사 & 긴 문장 축약",
        "💾 Tab 5: 제외 강좌 확인 및 설정",
    ]
)

# =========================================================================
# Tab 1: 🔍 엑셀 vs PDF 강의계획서 정밀 검수
# =========================================================================
with tab1:
    if crosscheck_result is None or active_rms_df is None:
        st.info("💡 상단에서 **RMS 엑셀 파일**과 **강의계획서 PDF 파일**을 업로드하면 7대 항목 정밀 대조가 실행됩니다.")
    else:
        # 1. 사전 검수 알림 및 폐강 경고
        pdf_stopped_df = crosscheck_result.get("pdf_stopped_courses_df", pd.DataFrame())
        if exclude_stopped and not pdf_stopped_df.empty:
            st.warning(
                f"⚠️ **현재 PDF에 수록된 강좌 중 {len(pdf_stopped_df)}건이 RMS상 '판매중지' 상태입니다.**\n\n"
                f"• **접수 오픈 전 사전 검수**를 진행하시는 경우라면 상단의 **`[ ] 판매중지 강좌 제외`** 체크를 해제하세요.\n"
                f"• 만약 **실제 폐강된 강좌**라면 배포용 강의계획서 PDF에서 해당 강좌의 삭제가 필요합니다."
            )
            with st.expander(f"📋 RMS 판매중지(폐강 의심) 강좌 리스트 ({len(pdf_stopped_df)}건 보기)", expanded=True):
                p_stopped_cols = [
                    "PDF_페이지",
                    "검수상태",
                    "강의상태",
                    "수강기호",
                    "과목",
                    "학년",
                    "강사명",
                    "PDF 강좌명",
                    "RMS 강좌명",
                    "강좌코드",
                    "수업시간",
                    "수강료",
                    "확인 및 조치사항",
                ]
                valid_p_stopped = [c for c in p_stopped_cols if c in pdf_stopped_df.columns]
                st.dataframe(
                    pdf_stopped_df[valid_p_stopped],
                    use_container_width=True,
                    hide_index=True,
                )

        st.markdown("### 🔍 7대 항목 정밀 대조 검수표")
        kpi = crosscheck_result.get("kpi", {})
        comp_df = crosscheck_result.get("comparison_df", pd.DataFrame())

        # 🚨 중대 오류(수강료/회차 불일치) 건수 집계 및 긴급 경고 배너
        critical_count = kpi.get("critical_error_count", 0)
        if critical_count == 0 and not comp_df.empty and "중대오류" in comp_df.columns:
            critical_count = int(comp_df["중대오류"].astype(str).str.startswith("🚨").sum())

        if critical_count > 0:
            st.error(
                f"🚨 **[중대 오류 발생: 수강료·수강회차 불일치 총 {critical_count}건 감지]**\n\n"
                f"학생 결제 오차 및 현장 수업 운영 착오를 방지하기 위해 **수강료** 또는 **회차** 불일치 강좌를 최우선으로 검토하고 수정해 주세요! "
                f"아래 필터에서 **`🚨 [중대 오류] 수강료·회차 불일치만 모아보기`**를 클릭하면 해당 강좌만 즉시 모아볼 수 있습니다."
            )

        k_col1, k_col2, k_col3, k_crit, k_baza, k_col4, k_col5 = st.columns(7)
        if exclude_stopped:
            k_col1.metric("총 RMS 유효 강좌", f"{kpi.get('total_rms', 0)}건", delta=f"판매중지 {len(stopped_rms_df)}건 제외" if len(stopped_rms_df) > 0 else None, delta_color="inverse")
        else:
            k_col1.metric("총 RMS 검수 강좌", f"{kpi.get('total_rms', 0)}건", delta=f"판매중지 {len(stopped_rms_df)}건 포함" if len(stopped_rms_df) > 0 else "전체 포함", delta_color="normal")
        k_col2.metric("정상 일치 강좌", f"{kpi.get('normal_count', 0)}건")
        k_col3.metric("전체 오류·확인필요", f"{kpi.get('error_count', 0)}건", delta_color="inverse")

        # 🚨 중대 오류 (수강료/회차) 전용 메트릭
        k_crit.metric(
            "🚨 수강료·회차 중대오류",
            f"{critical_count}건",
            delta="즉시 시정 필요" if critical_count > 0 else "정상",
            delta_color="inverse" if critical_count > 0 else "normal",
            help="학생 결제 및 수업 운영에 직결되는 수강료 및 개강/종강/진도표 회차 불일치 강좌 수입니다.",
        )

        # 🔴 바자관 인정기준(3T/6T) 불일치 메트릭
        baza_err_count = kpi.get("baza_error_count", 0)
        if baza_err_count == 0 and not comp_df.empty and "바자관시수 비교" in comp_df.columns:
            baza_err_count = int(comp_df["바자관시수 비교"].astype(str).str.startswith("🔴").sum())
        k_baza.metric(
            "🔴 바자관(3T·6T) 불일치",
            f"{baza_err_count}건",
            delta="확인 필요" if baza_err_count > 0 else "일치",
            delta_color="inverse" if baza_err_count > 0 else "normal",
            help="RMS 바자관 인정기준(3T, 6T 등)과 PDF 강의계획서 상단에 표기된 바자관 시수(3T, 6T 등) 불일치 건수입니다.",
        )

        # 🚨 강좌명(대괄호 포함) 불일치 메트릭
        t_mismatch = kpi.get("title_mismatch_count", 0)
        t_bracket = kpi.get("title_bracket_mismatch_count", 0)
        k_col4.metric(
            "🚨 강좌명 불일치",
            f"{t_mismatch}건",
            delta=f"대괄호 불일치 {t_bracket}건" if t_bracket > 0 else None,
            delta_color="inverse",
            help="RMS와 PDF의 강좌명이 앞단 대괄호([특강], [과목] 등) 또는 본문 표기에서 불일치하는 강좌 수입니다.",
        )
        k_col5.metric("PDF 미수록 강좌", f"{kpi.get('missing_pdf_count', 0)}건", delta_color="inverse")

        # 필터링 라디오 및 수업시간 필터
        filter_options = [
            "전체 강좌 보기 (판매중지 포함)",
            "🚨 [중대 오류] 수강료·회차 불일치만 모아보기",
            "🔴 바자관 인정기준(3T·6T) 불일치만 보기",
            "🔴 전체 오류 발생 강좌만 보기",
            "🚨 강좌명(대괄호 포함) 불일치만 보기",
            "판매 중 강좌만 보기",
            "판매중지 강좌만 보기",
            "⚪ PDF 미수록 강좌만 보기",
        ]
        col_rad, col_sched_filter = st.columns([3.8, 1.4])
        with col_rad:
            filter_status = st.radio(
                "표시할 강좌 필터:",
                options=filter_options,
                index=0,
                horizontal=True,
            )
        with col_sched_filter:
            sched_filter_status = st.selectbox(
                "⏱️ 수업시간 기준 필터:",
                options=["전체", "3시간 수업", "3시간 30분 수업", "4시간 수업", "🔴 수업시간 불일치"],
                index=0,
                key="tab2_sched_filter",
            )

        if not comp_df.empty:
            if filter_status == "🚨 [중대 오류] 수강료·회차 불일치만 모아보기":
                disp_df = comp_df[
                    comp_df.get("중대오류", pd.Series(dtype=str)).astype(str).str.startswith("🚨")
                ].copy()
            elif filter_status == "🔴 바자관 인정기준(3T·6T) 불일치만 보기":
                disp_df = comp_df[
                    comp_df.get("바자관시수 비교", pd.Series(dtype=str)).astype(str).str.startswith("🔴")
                ].copy()
            elif filter_status == "판매 중 강좌만 보기":
                disp_df = comp_df[comp_df["강의상태"].astype(str).str.contains("판매 중|판매중") & ~comp_df["강의상태"].astype(str).str.contains("중지")].copy()
            elif filter_status == "판매중지 강좌만 보기":
                disp_df = comp_df[comp_df["강의상태"].astype(str).str.contains("중지")].copy()
            elif filter_status == "🔴 전체 오류 발생 강좌만 보기":
                disp_df = comp_df[comp_df["검수상태"].astype(str).str.startswith(("🔴", "🟡", "⚠️"))].copy()
            elif filter_status == "🚨 강좌명(대괄호 포함) 불일치만 보기":
                disp_df = comp_df[comp_df["강좌명 일치여부"].astype(str).str.contains("불일치|차이")].copy()
            elif filter_status == "⚪ PDF 미수록 강좌만 보기":
                disp_df = comp_df[comp_df["검수상태"].astype(str).str.contains("⚪|미수록")].copy()
            else:
                disp_df = comp_df.copy()

            if sched_filter_status == "3시간 수업":
                disp_df = disp_df[
                    disp_df["수업시간 비교"].astype(str).str.contains("3시간")
                    & ~disp_df["수업시간 비교"].astype(str).str.contains("3시간 30분")
                ].copy()
            elif sched_filter_status == "3시간 30분 수업":
                disp_df = disp_df[
                    disp_df["수업시간 비교"].astype(str).str.contains("3시간 30분")
                ].copy()
            elif sched_filter_status == "4시간 수업":
                disp_df = disp_df[
                    disp_df["수업시간 비교"].astype(str).str.contains("4시간")
                ].copy()
            elif sched_filter_status == "🔴 수업시간 불일치":
                disp_df = disp_df[
                    disp_df["수업시간 비교"].astype(str).str.startswith("🔴")
                    | disp_df.get("중대오류", pd.Series(dtype=str)).astype(str).str.contains("수업시간")
                ].copy()

            # 시각적 구분: 강의상태 배지 표기
            if "강의상태" in disp_df.columns:
                disp_df["강의상태"] = disp_df["강의상태"].apply(
                    lambda x: "🟠 [판매중지]" if "중지" in str(x) else "🟢 판매 중"
                )

            view_cols = [
                "검수상태",
                "중대오류",
                "No",
                "수강기호",
                "과목",
                "학년",
                "강사명",
                "강좌명 일치여부",
                "RMS 강좌명",
                "PDF 강좌명",
                "PDF 페이지",
                "RMS 개강~종강(회차)",
                "PDF 개요 개강~종강(회차)",
                "PDF 1월진도표(첫날~끝날/회차)",
                "RMS 수업시간",
                "PDF 수업시간",
                "수업시간 비교",
                "RMS 수강료",
                "PDF 수강료",
                "RMS 바자관",
                "PDF 바자관",
                "바자관시수 비교",
                "오류 상세 내역",
                "자동 생성된 수정 요청 사항 요약",
                "강의상태",
                "강좌코드",
            ]
            valid_view_cols = [c for c in view_cols if c in disp_df.columns]

            col_legend, col_mode_sw = st.columns([3.8, 1.4])
            with col_legend:
                st.markdown(
                    """
                    <div style="font-size:0.84rem; display:flex; gap:12px; align-items:center; flex-wrap:wrap; margin-bottom:0.3rem;">
                        <span style="background:#EAFAF1; color:#1E8449; font-weight:bold; padding:3px 8px; border-radius:4px; border:1px solid #a9dfbf;">🟢 이상없음 (정상)</span>
                        <span style="background:#FEF9E7; color:#9A7D0A; font-weight:bold; padding:3px 8px; border-radius:4px; border:1px solid #F9E79F;">🟡 문구오류 (문구·대괄호 차이)</span>
                        <span style="background:#FADBD8; color:#78281F; font-weight:bold; padding:3px 8px; border-radius:4px; border:1px solid #F1948A;">🔴 중대한 오류 (수강료·회차·일정·시간)</span>
                        <span style="background:#F2F4F4; color:#5D6D7E; font-weight:bold; padding:3px 8px; border-radius:4px; border:1px solid #d5d8dc;">⚪ PDF 미수록</span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            with col_mode_sw:
                is_edit_mode = st.toggle("✏️ 셀 직접 편집 모드", value=False, key="tab2_cell_edit_mode")

            if not is_edit_mode:
                if disp_df.empty:
                    st.info("선택한 필터에 해당하는 강좌가 없습니다.")
                else:
                    styled_disp_df = style_comparison_dataframe(disp_df[valid_view_cols].reset_index(drop=True))
                    st.dataframe(
                        styled_disp_df,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "중대오류": st.column_config.TextColumn(
                                "🚨 중대오류",
                                help="수강료 또는 회차 불일치 등 결제 및 운영에 치명적인 오류",
                            ),
                            "수강기호": st.column_config.TextColumn(
                                "수강기호",
                                help="RMS 엑셀에 등록된 강좌 고유 수강기호입니다.",
                            ),
                            "RMS 수강료": st.column_config.NumberColumn(
                                "RMS 수강료",
                                format="%d원",
                            ),
                            "PDF 수강료": st.column_config.NumberColumn(
                                "PDF 수강료",
                                format="%d원",
                            ),
                            "강좌명 일치여부": st.column_config.TextColumn(
                                "강좌명(대괄호) 일치여부",
                            ),
                        },
                    )
            else:
                st.caption(
                    "💡 **[RMS vs PDF 강의명 좌우 인접 대조 및 직접 편집]** "
                    "셀을 더블 클릭하여 오탈자나 강의명을 직접 수정할 수 있으며, 수정된 내용은 엑셀 다운로드에 즉시 반영됩니다."
                )

                disabled_cols = [
                    c for c in valid_view_cols
                    if c not in ("RMS 강좌명", "PDF 강좌명", "자동 생성된 수정 요청 사항 요약")
                ]

                edited_df = st.data_editor(
                    disp_df[valid_view_cols],
                    use_container_width=True,
                    hide_index=True,
                    disabled=disabled_cols,
                    column_config={
                        "중대오류": st.column_config.TextColumn(
                            "🚨 중대오류",
                            help="수강료 또는 회차 불일치 등 결제 및 운영에 치명적인 오류",
                        ),
                        "수강기호": st.column_config.TextColumn(
                            "수강기호",
                            help="RMS 엑셀에 등록된 강좌 고유 수강기호입니다.",
                        ),
                        "RMS 수강료": st.column_config.NumberColumn(
                            "RMS 수강료",
                            format="%d원",
                            help="RMS 시스템 등록 수강료",
                        ),
                        "PDF 수강료": st.column_config.NumberColumn(
                            "PDF 수강료",
                            format="%d원",
                            help="강의계획서 PDF 기재 수강료",
                        ),
                        "강좌명 일치여부": st.column_config.TextColumn(
                            "강좌명(대괄호) 일치여부",
                            help="RMS와 PDF 강좌명의 앞단 대괄호([특강], [과목] 등) 및 본문 문구 완전 일치 여부",
                        ),
                        "RMS 강좌명": st.column_config.TextColumn(
                            "RMS 강의명 ✏️",
                            help="RMS 등록 강좌명입니다. 더블 클릭하여 직접 수정할 수 있습니다.",
                        ),
                        "PDF 강좌명": st.column_config.TextColumn(
                            "PDF 강의명 ✏️",
                            help="PDF 수록 강좌명입니다. 더블 클릭하여 직접 수정할 수 있습니다.",
                        ),
                        "강의상태": st.column_config.TextColumn(
                            "강의상태",
                            help="판매 중 / 판매중지 상태",
                        ),
                    },
                    key="tab2_comparison_data_editor",
                )

                # 사용자가 표에서 직접 수정한 강의명을 원본 comparison_df에 즉시 동기화
                if edited_df is not None and not edited_df.empty:
                    has_updates = False
                    for _, e_row in edited_df.iterrows():
                        e_code = e_row.get("강좌코드")
                        e_no = e_row.get("No")
                        e_rms_t = e_row.get("RMS 강좌명")
                        e_pdf_t = e_row.get("PDF 강좌명")
                        e_fix_t = e_row.get("자동 생성된 수정 요청 사항 요약")

                        mask = None
                        if e_code and e_code in comp_df["강좌코드"].values:
                            mask = comp_df["강좌코드"] == e_code
                        elif e_no and e_no in comp_df["No"].values:
                            mask = comp_df["No"] == e_no

                        if mask is not None and mask.any():
                            old_rms = comp_df.loc[mask, "RMS 강좌명"].iloc[0]
                            old_pdf = comp_df.loc[mask, "PDF 강좌명"].iloc[0]
                            if old_rms != e_rms_t or old_pdf != e_pdf_t:
                                comp_df.loc[mask, "RMS 강좌명"] = e_rms_t
                                comp_df.loc[mask, "PDF 강좌명"] = e_pdf_t
                                from core.matcher import verify_course_title_match
                                t_v = verify_course_title_match(str(e_rms_t or ""), str(e_pdf_t or ""))
                                comp_df.loc[mask, "강좌명 일치여부"] = t_v.get("status", "⚪ 미확인")
                                if e_fix_t is not None:
                                    comp_df.loc[mask, "자동 생성된 수정 요청 사항 요약"] = e_fix_t
                                has_updates = True

                    if has_updates:
                        crosscheck_result["comparison_df"] = comp_df
                        st.session_state["crosscheck_result"] = crosscheck_result

            # 디자인팀 및 강사용 수정 요청 안내문 자동 생성
            st.markdown("---")
            with st.expander("📢 디자인팀 / 강사용 [수정 요청 메시지] 자동 생성 결과"):
                err_only_df = crosscheck_result.get("error_df", pd.DataFrame())
                msg_dict = generate_pdf_fix_request_messages(err_only_df, target_ym=selected_rms_ym)
                if msg_dict:
                    st.text_area("전체 통합 수정 요청문", value=msg_dict.get("__ALL__", ""), height=220)
                else:
                    st.info("수정이 필요한 오류 강좌가 없습니다.")

# =========================================================================
# Tab 4: ✍️ 맞춤법 검사 & 긴 문장 축약 / AI 강의명 제안
# =========================================================================
with tab4:
    subtab_text, subtab_ai = st.tabs(
        [
            "📝 서브탭 A: 맞춤법·오탈자 검사 & 긴 문장 축약",
            "⚡ 서브탭 B: 15자 이내 초단축 임팩트 강의명 제안",
        ]
    )

    # -------------------------------------------------------------
    # 서브탭 A: 맞춤법, 기호(■) 통일 및 긴 문장 축약
    # -------------------------------------------------------------
    with subtab_text:
        if crosscheck_result is None or syllabus_pdf_df is None:
            st.info("💡 강의계획서 PDF를 업로드하면 맞춤법·오탈자 및 55자 초과 문장축약 검수가 자동으로 실행됩니다.")
        else:
            if "custom_spelling_df" in st.session_state:
                spelling_df = st.session_state["custom_spelling_df"]
            else:
                spelling_df = crosscheck_result.get("spelling_df", pd.DataFrame())

            long_sentence_df = crosscheck_result.get("long_sentence_df", pd.DataFrame())
            combined_proofread_df = crosscheck_result.get("combined_proofread_df", pd.DataFrame())
            course_unified_texts = crosscheck_result.get("course_unified_texts", {})

            # 1. 상단 2대 요약 KPI 카드
            st.markdown("#### 📊 맞춤법·오탈자 및 긴 문장 축약 현황 요약")
            st.caption("강의계획서 본문 내 맞춤법·오탈자를 검사하고, 55자 이상의 긴 문장에 대해 가독성 개선을 위한 간략화 축약안(서술형/개조식)을 제안합니다.")
            kpi_c1, kpi_c2 = st.columns(2)
            with kpi_c1:
                kpi_c1.metric("🔴 맞춤법·오탈자", f"{len(spelling_df)}건")
            with kpi_c2:
                kpi_c2.metric("✂️ 긴 문장 축약 권장", f"{len(long_sentence_df)}건")

            col_filter, col_sp_btn = st.columns([3, 2])
            with col_filter:
                filter_opt = st.radio(
                    "🔍 **오류 유형별 빠른 필터**",
                    [
                        "전체 보기",
                        "🔴 맞춤법·오탈자만",
                        "✂️ 긴 문장 축약만",
                    ],
                    horizontal=True,
                    key="radio_proofread_filter",
                )
            with col_sp_btn:
                btn_run_ext_spell = st.button("⚡ **외부 정밀 맞춤법 추가 스캔 (10개 병렬 스레드)**", type="primary", use_container_width=True)

            if btn_run_ext_spell:
                with st.spinner("⚡ 10개 병렬 스레드로 외부 정밀 맞춤법을 고속 스캔 중입니다..."):
                    courses_for_ext = syllabus_pdf_df.to_dict(orient="records")
                    ext_hits = batch_run_external_spelling_parallel(
                        pdf_courses=courses_for_ext,
                        gemini_api_key=gemini_key_input or None,
                        max_workers=10,
                    )
                    if ext_hits:
                        ext_df = pd.DataFrame(ext_hits)
                        merged_spell = pd.concat([spelling_df, ext_df], ignore_index=True)
                        if "원문문장" in merged_spell.columns and "대상어구" in merged_spell.columns:
                            merged_spell = merged_spell.drop_duplicates(subset=["강좌명", "원문문장", "대상어구"])
                        st.session_state["custom_spelling_df"] = merged_spell
                        if crosscheck_result is not None:
                            crosscheck_result["spelling_df"] = merged_spell

                        # combined_proofread_df에도 추가 반영
                        ext_comb_rows = []
                        for eh in ext_hits:
                            ext_comb_rows.append({
                                "강사명": eh.get("강사명", ""),
                                "강좌명": eh.get("강좌명", ""),
                                "교정 구분": "🔴 외부 맞춤법",
                                "발견 항목": f"{eh.get('target_word', '-')} → {eh.get('replacement_word', '-')}",
                                "PDF 원문 단락": eh.get("원문문장", ""),
                                "✅ 교정 완료 단락 (오타 수정본)": eh.get("교정문장", ""),
                                "사유": eh.get("사유", "외부 정밀 맞춤법 교정"),
                            })
                        if ext_comb_rows:
                            new_comb = pd.concat([combined_proofread_df, pd.DataFrame(ext_comb_rows)], ignore_index=True)
                            combined_proofread_df = new_comb
                            crosscheck_result["combined_proofread_df"] = new_comb

                        st.success(f"🎉 총 {len(ext_hits)}건의 외부 정밀 맞춤법 교정안이 10개 병렬 스레드로 신속하게 스캔 완료되었습니다.")
                        st.rerun()
                    else:
                        st.info("ℹ️ 외부 정밀 맞춤법 스캔 결과 추가 오류가 발견되지 않았습니다. (내장 규칙 120종 결과 유지)")

            # 2. 통합 검수 결과 테이블
            st.markdown("---")
            if combined_proofread_df is not None and not combined_proofread_df.empty:
                # 이전 세션/캐시 호환성: 컬럼명 정규화
                if "✅ 교정 완료 단락 (■ 통일 + 오타 수정본)" in combined_proofread_df.columns:
                    combined_proofread_df = combined_proofread_df.rename(
                        columns={"✅ 교정 완료 단락 (■ 통일 + 오타 수정본)": "✅ 교정 완료 단락 (오타 수정본)"}
                    )
                # 이전 세션의 기호통일/비허용부호 잔여 행 자동 제외
                if "교정 구분" in combined_proofread_df.columns:
                    combined_proofread_df = combined_proofread_df[
                        ~combined_proofread_df["교정 구분"].str.contains("비허용|기호통일", na=False)
                    ]

                filtered_df = combined_proofread_df.copy()
                if filter_opt == "🔴 맞춤법·오탈자만":
                    filtered_df = filtered_df[filtered_df["교정 구분"].str.contains("맞춤법|오탈자", na=False)]
                elif filter_opt == "✂️ 긴 문장 축약만":
                    filtered_df = filtered_df[filtered_df["교정 구분"].str.contains("긴 문장|축약", na=False)]

                st.markdown(f"##### 📋 검수 결과 목록 (총 {len(filtered_df)}건)")
                if not filtered_df.empty:
                    preferred_proof_cols = [
                        "강사명",
                        "강좌명",
                        "교정 구분",
                        "발견 항목",
                        "PDF 원문 단락",
                        "✅ 교정 완료 단락 (오타 수정본)",
                        "사유",
                    ]
                    valid_proof_cols = [c for c in preferred_proof_cols if c in filtered_df.columns]
                    if not valid_proof_cols:
                        valid_proof_cols = filtered_df.columns.tolist()

                    st.dataframe(
                        filtered_df[valid_proof_cols],
                        use_container_width=True,
                        hide_index=True,
                    )
                else:
                    st.success(f"✅ 선택한 필터 '{filter_opt}'에 해당하는 항목이 없습니다.")
            else:
                st.success("✅ 감지된 맞춤법 오류 또는 55자 초과 긴 문장이 없습니다.")

            # 3. 하단 강좌별 완성형 텍스트 원클릭 복사 박스
            if course_unified_texts:
                st.markdown("---")
                st.markdown("#### 📋 강좌별 맞춤법·오탈자 교정 완료 텍스트 원클릭 복사")
                st.caption("각 강좌를 펼치면 맞춤법 및 오탈자가 전면 교정된 완성본 텍스트가 표시됩니다. 코드 박스 우측 상단 복사 아이콘을 눌러 브로슈어나 RMS에 바로 활용하세요.")

                for (inst, c_title), unified_text in course_unified_texts.items():
                    if unified_text:
                        with st.expander(f"📖 [{inst}] {c_title}"):
                            st.code(unified_text, language="text")

    # -------------------------------------------------------------
    # 서브탭 B: PDF 계획서 기반 스마트 패스 & 수정 추천
    # -------------------------------------------------------------
    with subtab_ai:
        st.markdown("### ⚡ PDF 계획서 기반 스마트 패스 & 수정 추천 AI 리브랜딩 (Gemini 3.8)")
        st.markdown(
            "강의계획서(PDF)의 **추천대상·강의특징·관리프로그램**을 AI가 스스로 종합 검토하여, "
            "시그니처 브랜드가 확립된 강좌는 **기존 유지(패스)**하고, 평이한 강좌명만 골라 **대괄호 태그 유지 + 15자 이내 핵심 임팩트 강의명**으로 추천합니다."
        )

        if active_rms_df is not None:
            # PDF 강좌 매핑 사전 구축 (강사명 및 강좌명 기준, Dict 변환으로 참/거짓 모호성 에러 원천 차단)
            pdf_map = {}
            if syllabus_pdf_df is not None and not syllabus_pdf_df.empty:
                for _, p_row in syllabus_pdf_df.iterrows():
                    p_dict = p_row.to_dict()
                    p_inst = str(p_dict.get("강사명", "") or p_dict.get("강사명_원본", "")).strip()
                    pdf_map.setdefault(p_inst, []).append(p_dict)

            courses_for_ai = []
            for idx, r_row in active_rms_df.iterrows():
                c_item = r_row.to_dict()
                r_inst = str(r_row.get("강사", "") or r_row.get("강사명", "")).strip()
                r_title = str(r_row.get("강좌명", "")).strip()

                matched_p = None
                if r_inst in pdf_map:
                    candidates = pdf_map[r_inst]
                    for cand in candidates:
                        cand_title = str(cand.get("강좌명", "") or cand.get("순수강좌명", "")).strip()
                        if cand_title == r_title or r_title in cand_title or cand_title in r_title:
                            matched_p = cand
                            break
                    if matched_p is None and len(candidates) > 0:
                        matched_p = candidates[0]

                if matched_p is not None:
                    c_item["PDF 강좌명"] = matched_p.get("강좌명", r_title)
                    p_full_text = str(matched_p.get("원문전체텍스트", "") or "\n".join(matched_p.get("강좌_텍스트리스트", [])))
                    p_ctx = extract_course_details_from_pdf_text(p_full_text)
                    c_item["추천대상"] = matched_p.get("추천대상") or p_ctx["추천대상"]
                    c_item["강의특징_요약"] = p_ctx["강의특징"]
                    c_item["관리프로그램_요약"] = p_ctx["관리프로그램"]
                    c_item["주차별진도계획_요약"] = matched_p.get("주차별진도계획_요약", "")
                else:
                    c_item["PDF 강좌명"] = r_title

                courses_for_ai.append(c_item)

            col_ai_btn, col_ai_cnt = st.columns([2, 3])
            with col_ai_btn:
                btn_run_ai = st.button("✨ **임팩트 강의명 스마트 분석 실행**", type="primary", use_container_width=True)

            if btn_run_ai:
                progress_bar = st.progress(0.0)
                status_text = st.empty()

                def _ai_progress(cur: int, tot: int, name: str) -> None:
                    progress_bar.progress(cur / tot)
                    status_text.caption(f"🤖 PDF 계획서 기반 스마트 분석 중 ({cur}/{tot}): **{name}**")

                ai_results = batch_suggest_course_titles(
                    course_list=courses_for_ai,
                    api_key=gemini_key_input or None,
                    direction="스마트 분석",
                    progress_callback=_ai_progress,
                )
                progress_bar.empty()
                status_text.empty()

                st.session_state["ai_titles_df"] = pd.DataFrame(ai_results)
                if crosscheck_result is not None:
                    crosscheck_result["ai_titles_df"] = st.session_state["ai_titles_df"]
                st.success(f"🎉 **총 {len(ai_results)}개 강좌의 스마트 패스 및 임팩트 강의명 분석이 완료되었습니다.**")
                st.rerun()

            # 결과 데이터프레임 표시
            ai_df = st.session_state.get("ai_titles_df")
            if ai_df is not None and not ai_df.empty:
                # 1. 상단 요약 배지
                if "needs_revision" in ai_df.columns:
                    rev_mask = ai_df["needs_revision"].fillna(False).astype(bool)
                elif "판정" in ai_df.columns:
                    rev_mask = ai_df["판정"].fillna("").astype(str).str.contains("수정")
                elif "판정결과" in ai_df.columns:
                    rev_mask = ai_df["판정결과"].fillna("").astype(str).str.contains("수정")
                else:
                    rev_mask = pd.Series([False] * len(ai_df), index=ai_df.index)
                rev_cnt = int(rev_mask.sum())
                keep_cnt = len(ai_df) - rev_cnt

                st.markdown(
                    f"""
                    <div style="background: #f0fdf4; border: 1.5px solid #22c55e; border-radius: 8px; padding: 0.85rem 1.25rem; margin-bottom: 0.8rem; display: flex; align-items: center; justify-content: space-between;">
                        <span style="font-size: 1.05rem; font-weight: 700; color: #15803d;">
                            📊 전체 {len(ai_df)}개 강좌 분석 완료 — &nbsp;🔧 수정 추천 : {rev_cnt}건 &nbsp;|&nbsp; ✅ 기존 유지(패스) : {keep_cnt}건
                        </span>
                        <span style="font-size: 0.88rem; color: #166534; font-weight: 600;">
                            Gemini 3.8 PDF 컨텍스트 기반 스마트 패스 엔진 가동
                        </span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

                # AI 추천 강의명 전용 다운로드 액션 바
                col_ai_down1, col_ai_down2, col_ai_down3 = st.columns([1.5, 1.8, 1.2])
                with col_ai_down1:
                    ai_only_bytes = export_ai_titles_only_excel(ai_df)
                    st.download_button(
                        label="📥 **AI 추천 강의명 전용 엑셀 (.xlsx)**",
                        data=ai_only_bytes,
                        file_name=f"러셀대치_AI추천강의명_리브랜딩_{selected_rms_ym}_{datetime.now().strftime('%m%d_%H%M')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                        key="btn_down_ai_only_excel",
                        help="스마트 패스 및 15자 이내 핵심 강의명 제안 결과만 깔끔하게 서식화된 전용 엑셀입니다.",
                    )
                with col_ai_down2:
                    st.download_button(
                        label="📥 **전 항목 통합 결과지 엑셀 (.xlsx)**",
                        data=excel_bytes,
                        file_name=f"러셀대치_강의계획서_종합검수결과_{selected_rms_ym}_{datetime.now().strftime('%m%d_%H%M')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_down_full_excel_tab3",
                        help="Sheet 0(올인원)부터 Sheet 7(AI추천강의명)까지 모든 시트가 수록된 통합 마스터 엑셀입니다.",
                    )
                with col_ai_down3:
                    ai_tsv_str = ai_df.to_csv(index=False, sep="\t")
                    render_google_sheets_copy_button(
                        tsv_text=ai_tsv_str,
                        button_label="📋 표 전체 복사 (시트 붙여넣기)",
                        height=38,
                    )

                # 라디오 필터: [🔧 수정 추천이 필요한 강좌만 모아보기 (기본값)] vs [전체 강좌 보기 (기존 유지 포함)]
                filter_ai_view = st.radio(
                    "표시 필터:",
                    options=["🔧 수정 추천이 필요한 강좌만 모아보기", "📋 전체 강좌 보기 (기존 유지 포함)"],
                    horizontal=True,
                    key="radio_filter_ai_view",
                )

                if filter_ai_view.startswith("🔧"):
                    disp_ai_df = ai_df[rev_mask].copy()
                    st.caption(f"💡 평이하여 15자 이내 핵심 리브랜딩이 추천된 **{len(disp_ai_df)}건의 강좌**만 표시 중입니다.")
                else:
                    disp_ai_df = ai_df.copy()
                    st.caption(f"💡 기존 유지(스마트 패스) 강좌를 포함한 **전체 {len(disp_ai_df)}건의 강좌**를 표시 중입니다.")

                if "강의상태" not in disp_ai_df.columns:
                    disp_ai_df["강의상태"] = "판매 중"

                table_cols = [
                    "판정",
                    "강의상태",
                    "과목",
                    "학년",
                    "강사명",
                    "현재 강좌명",
                    "임팩트 점수",
                    "판정 사유 및 피드백",
                    "⚡ 추천 강의명",
                ]
                valid_tbl_cols = [c for c in table_cols if c in disp_ai_df.columns]

                st.dataframe(
                    disp_ai_df[valid_tbl_cols],
                    use_container_width=True,
                    column_config={
                        "임팩트 점수": st.column_config.NumberColumn("임팩트 점수", format="%d점"),
                    },
                    hide_index=True,
                )

                st.markdown("---")
                st.markdown("#### 🎴 개별 강좌 상세 카드 및 실시간 재추천")
                sel_c_idx = st.selectbox(
                    "상세 카드 및 재추천을 확인할 강좌를 선택하세요:",
                    options=range(len(ai_df)),
                    format_func=lambda i: f"[{ai_df.iloc[i].get('판정', ai_df.iloc[i].get('판정결과', ''))}] [{ai_df.iloc[i]['과목']} {ai_df.iloc[i]['강사명']}T] {ai_df.iloc[i].get('현재 강좌명', ai_df.iloc[i].get('현재강의명', ''))}",
                )
                c_data = ai_df.iloc[sel_c_idx].to_dict()
                is_keep = not bool(c_data.get("needs_revision", False)) or ("기존 유지" in str(c_data.get("판정", c_data.get("판정결과", ""))))

                if is_keep:
                    st.success(
                        f"✅ **[기존 강의명 유지 (스마트 패스)]** 강사 고유의 시그니처 브랜드가 확립되어 있거나 특장점이 직관적이어서 새 이름을 추천하지 않습니다.\n\n"
                        f"• **현재 강의명:** `{c_data.get('현재 강좌명', c_data.get('현재강의명', ''))}`\n"
                        f"• **판정 점수:** {c_data.get('임팩트 점수', c_data.get('임팩트점수', 85))}점\n"
                        f"• **판정 사유 및 피드백:** {c_data.get('판정 사유 및 피드백', c_data.get('판정사유', ''))}"
                    )
                else:
                    rec_title = c_data.get("⚡ 추천 강의명") or c_data.get("⚡ 추천 강의명 1 (직관·시그니처형)", "")
                    _, rec_body = extract_bracket_prefix_and_body(rec_title)
                    rec_body_len = len(rec_body) if rec_body else len(rec_title)

                    st.markdown(
                        f"""
                        <div class="proposal-card" style="border: 1.5px solid #3b82f6; background: #f8fafc; border-radius: 8px; padding: 1.1rem 1.25rem;">
                            <div class="proposal-title" style="font-weight: 700; color: #1d4ed8; font-size: 0.95rem;">⚡ AI 추천 강의명 (대괄호 태그 보존 + 15자 이내 핵심 임팩트)</div>
                            <h3 style="color: #1e3a8a; margin: 0.5rem 0;">{rec_title}</h3>
                            <p style="font-size: 0.85rem; color: #475569; margin: 0;">글자수: 본문 {rec_body_len}자 (전체 {len(rec_title)}자) | PDF 특징·대상 반영 리브랜딩</p>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                    st.info(f"💡 **판정 사유 및 피드백:** {c_data.get('판정 사유 및 피드백', c_data.get('판정사유', ''))}")

                if st.button(f"🔄 [{c_data['강사명']}T {c_data.get('현재 강좌명', c_data.get('현재강의명', ''))}] 이 강좌만 다시 분석/추천받기"):
                    with st.spinner("AI가 강의계획서 내용을 바탕으로 강좌명을 다시 분석 중입니다..."):
                        new_sug = suggest_course_titles_with_gemini(
                            course_info=courses_for_ai[sel_c_idx],
                            api_key=gemini_key_input or None,
                        )
                        ai_df.at[sel_c_idx, "판정"] = new_sug["status_badge"]
                        ai_df.at[sel_c_idx, "판정결과"] = new_sug["status_badge"]
                        ai_df.at[sel_c_idx, "needs_revision"] = new_sug["needs_revision"]
                        ai_df.at[sel_c_idx, "임팩트 점수"] = new_sug["impact_score"]
                        ai_df.at[sel_c_idx, "임팩트점수"] = new_sug["impact_score"]
                        ai_df.at[sel_c_idx, "판정 사유 및 피드백"] = new_sug["evaluation_reason"]
                        ai_df.at[sel_c_idx, "판정사유"] = new_sug["evaluation_reason"]
                        ai_df.at[sel_c_idx, "진단비평"] = new_sug["evaluation_reason"]
                        ai_df.at[sel_c_idx, "⚡ 추천 강의명"] = new_sug["recommended_title"]
                        ai_df.at[sel_c_idx, "⚡ 추천 강의명 1 (직관·시그니처형)"] = new_sug["recommended_title"]
                        ai_df.at[sel_c_idx, "🔥 추천 강의명 2 (킬러·임팩트형)"] = new_sug["recommended_title"]
                        ai_df.at[sel_c_idx, "제안1_초단축직관형"] = new_sug["recommended_title"]
                        ai_df.at[sel_c_idx, "제안2_초단축시그니처"] = new_sug["recommended_title"]
                        st.session_state["ai_titles_df"] = ai_df
                        st.rerun()

# =========================================================================
# Tab 5: 💾 제외 강좌 확인 및 설정
# =========================================================================
with tab5:
    # -------------------------------------------------------------
    # 섹션 1: 판매중지로 제외된 강좌 전체 목록
    # -------------------------------------------------------------
    st.markdown(f"### 🚫 1. RMS '판매중지' 강좌 목록 ({len(stopped_rms_df)}건)")
    if stopped_rms_df.empty:
        st.success("✅ 현재 RMS 엑셀 파일에 '판매중지'로 등록된 강좌가 없습니다.")
    else:
        if exclude_stopped:
            st.caption("아래 강좌들은 RMS 상에서 '판매중지' 상태여서 검수 및 통계 집계에서 제외되었습니다 (상단 토글 체크 해제 시 전체 검수 가능):")
        else:
            st.caption("아래 강좌들은 RMS 상에서 '판매중지' 상태이나, 현재 상단 토글 설정에 따라 전체 검수 및 대조가 함께 진행되었습니다:")
        stopped_cols = [
            "No",
            "강의상태",
            "수강기호",
            "강좌코드",
            "영역",
            "과목",
            "학년",
            "강사",
            "강좌명",
            "간결수업시간",
            "개강일_짧은표시",
            "종강일_짧은표시",
            "수강료",
            "판매",
        ]
        valid_stopped_cols = [c for c in stopped_cols if c in stopped_rms_df.columns]
        st.dataframe(
            stopped_rms_df[valid_stopped_cols],
            use_container_width=True,
            hide_index=True,
        )

    st.markdown("---")
    # -------------------------------------------------------------
    # 섹션 2: 강사명 정규화 매핑 사전 설정
    # -------------------------------------------------------------
    st.markdown("### 🏷️ 2. 강사명 정규화 및 매핑 사전 관리")
    st.caption("PDF 상의 표기(예: '박소현')와 RMS 상의 등록명(예: '박소현(리아)')이 다른 경우 매핑 규칙을 추가하세요.")
    mappings = mapper.mappings
    st.dataframe(pd.DataFrame(mappings), use_container_width=True, hide_index=True)

# =========================================================================
# Tab 2: 🖨️ 강의계획서 개별/일괄 출력 (정규 우선 + 요일·시간 빠른 순 + 복사기 스테이플 최적화)
# =========================================================================
with tab2:
    st.markdown(
        f"### 🖨️ 강의계획서 PDF 개별/일괄 출력 (정규 우선 정렬 · 복사기 스테이플 최적화) "
        f"<span style='background:#eff6ff; color:#1d4ed8; border:1px solid #93c5fd; font-size:0.8rem; font-weight:700; padding:3px 9px; border-radius:6px; vertical-align:middle; margin-left:6px;'>🚀 {APP_VERSION} ({BUILD_DATE} 업데이트)</span>",
        unsafe_allow_html=True,
    )
    st.caption(
        f"**[{APP_VERSION} 업데이트 ({BUILD_DATE})]** ① 수강기호 `'노출용'` 강좌 및 동일 강사 중복 페이지 원천 제외 · "
        "② 동일 강사 다수업 **`[1순위: 정규(요일·시간 빠른 순) ➔ 2순위: 특강(요일·시간 빠른 순)]`** 자동 정렬 · "
        "③ 교무실 복사기 양면 인쇄 및 **강사별 스테이플(홀수 묶음 뒤 백지 자동 삽입 & 스테이플 전용 ZIP)** 최적화"
    )

    print_pdf_bytes = active_pdf_bytes or st.session_state.get("active_pdf_bytes") or st.session_state.get("raw_pdf_bytes")
    if not print_pdf_bytes:
        st.info("💡 상단에서 **강의계획서 PDF 파일**을 업로드하면 학년·과목·강사·수강기호별 다매수 PDF 출력이 활성화됩니다.")
    else:
        # RMS 원본 수업시간 보조 조회 맵 구성
        rms_sched_by_code: Dict[str, str] = {}
        if active_rms_df is not None and not active_rms_df.empty:
            for _, r_item in active_rms_df.iterrows():
                c_code = str(r_item.get("강좌코드", "") or "").strip()
                c_sched = str(
                    r_item.get("간결수업시간", "")
                    or r_item.get("표준수업시간", "")
                    or r_item.get("수업시간", "")
                    or ""
                ).strip()
                if c_code and c_sched:
                    rms_sched_by_code[c_code] = c_sched

        # 출력 대상 원본 강좌 목록 수집
        raw_printable_rows: List[Dict[str, Any]] = []
        if crosscheck_result is not None and not crosscheck_result.get("comparison_df", pd.DataFrame()).empty:
            c_df = crosscheck_result["comparison_df"]
            for idx_r, row in c_df.iterrows():
                p_range = str(row.get("PDF 페이지", "-")).strip()
                if p_range and p_range not in ("-", "nan", "None") and parse_page_range_str(p_range):
                    rms_title = str(row.get("RMS 강좌명", "") or "").strip()
                    raw_grade = str(row.get("학년", "") or "").strip()
                    disp_grade = raw_grade if raw_grade else normalize_grade_bucket("", rms_title)
                    c_code = str(row.get("강좌코드", "") or "").strip()
                    sched_val = (
                        rms_sched_by_code.get(c_code, "")
                        or str(row.get("수업시간 비교", "") or "").strip()
                    )
                    sym_val = str(row.get("수강기호", "-") or "-").strip()
                    raw_printable_rows.append(
                        {
                            "_row_id": f"r_{idx_r}_{sym_val}_{p_range}",
                            "수강기호": sym_val,
                            "학년": disp_grade,
                            "과목": str(row.get("과목", "") or "").strip(),
                            "강사명": str(row.get("RMS_강사명", "") or row.get("강사명", "") or "").strip(),
                            "RMS 강좌명": rms_title,
                            "PDF 강좌명": str(row.get("PDF 강좌명", "") or "").strip(),
                            "수업시간": sched_val,
                            "PDF 페이지": p_range,
                        }
                    )
        elif syllabus_pdf_df is not None and not syllabus_pdf_df.empty:
            for idx_p, row in syllabus_pdf_df.iterrows():
                p_range = str(row.get("페이지_범위", "-")).strip()
                if p_range and p_range not in ("-", "nan", "None") and parse_page_range_str(p_range):
                    pdf_title = str(row.get("강좌명", "") or "").strip()
                    raw_grade = str(row.get("대상학년", "") or "").strip()
                    disp_grade = raw_grade if raw_grade else normalize_grade_bucket("", pdf_title)
                    sched_val = str(
                        row.get("간결수업시간", "")
                        or row.get("표준수업시간", "")
                        or row.get("수업시간_원본", "")
                        or ""
                    ).strip()
                    raw_printable_rows.append(
                        {
                            "_row_id": f"p_{idx_p}_{p_range}",
                            "수강기호": "-",
                            "학년": disp_grade,
                            "과목": str(row.get("과목", "") or "").strip(),
                            "강사명": str(row.get("강사명", "") or "").strip(),
                            "RMS 강좌명": pdf_title,
                            "PDF 강좌명": pdf_title,
                            "수업시간": sched_val,
                            "PDF 페이지": p_range,
                        }
                    )

        # 수강기호 '노출용' 제외 여부 (하단 체크박스와 연동, 기본값 False = 원천 제외)
        include_exposure_flag = bool(st.session_state.get("tab5_include_exposure", False))
        printable_rows, prep_stats = prepare_and_sort_printable_courses(
            raw_printable_rows,
            include_exposure=include_exposure_flag,
            deduplicate_same_pages=(not include_exposure_flag),
        )

        if not printable_rows:
            st.warning("⚠️ 매칭된 PDF 페이지 정보가 있는 출력 대상 강좌가 없습니다. RMS 엑셀 및 PDF 파일을 확인해 주세요.")
            st.checkbox(
                "'노출용' 수강기호 강좌도 목록에 표시 (기본: 제외됨)",
                value=False,
                key="tab5_include_exposure",
            )
        else:
            print_df = pd.DataFrame(printable_rows)

            # 데이터셋 변경 시 선택 상태 안전 초기화
            rms_hash_val = st.session_state.get("rms_file_hash", "none")
            pdf_hash_val = st.session_state.get("pdf_files_hash", "none")
            data_sig = f"{rms_hash_val}_{pdf_hash_val}_{len(print_df)}_{include_exposure_flag}"
            if st.session_state.get("tab5_data_sig") != data_sig:
                st.session_state["tab5_data_sig"] = data_sig
                st.session_state["tab5_selected_ids"] = set()
                st.session_state["tab5_editor_seed_ids"] = set()
                st.session_state["tab5_prev_filters"] = None
                st.session_state["tab5_editor_ver"] = 0
                st.session_state["tab5_show_preview"] = False
                st.session_state["tab5_auto_print"] = False

            if "tab5_selected_ids" not in st.session_state:
                st.session_state["tab5_selected_ids"] = set()
            if "tab5_editor_seed_ids" not in st.session_state:
                st.session_state["tab5_editor_seed_ids"] = set(st.session_state["tab5_selected_ids"])
            if "tab5_editor_ver" not in st.session_state:
                st.session_state["tab5_editor_ver"] = 0

            # 강사별 묶음 페이지 수 및 순번 사전 계산
            inst_page_map: Dict[str, Set[int]] = {}
            inst_order_list: List[str] = []
            for r in printable_rows:
                inst_name = str(r.get("강사명", "") or "미지정").strip()
                if inst_name not in inst_page_map:
                    inst_page_map[inst_name] = set()
                    inst_order_list.append(inst_name)
                p_indices = parse_page_range_str(str(r.get("PDF 페이지", "")))
                inst_page_map[inst_name].update(p_indices)

            prevent_duplex_val = st.session_state.get("tab5_duplex_blank", True)
            for r in printable_rows:
                inst_name = str(r.get("강사명", "") or "미지정").strip()
                seq_idx = inst_order_list.index(inst_name) + 1 if inst_name in inst_order_list else 1
                r["강사 묶음 순번"] = f"묶음 #{seq_idx:02d} ({inst_name}T)"
                raw_p_cnt = len(inst_page_map.get(inst_name, set()))
                if prevent_duplex_val and raw_p_cnt % 2 == 1:
                    r["묶음 총페이지(스테이플 단위)"] = f"{raw_p_cnt}p (양면시 {raw_p_cnt+1}p)"
                else:
                    r["묶음 총페이지(스테이플 단위)"] = f"{raw_p_cnt}p"

                c_type_raw = str(r.get("강좌구분(정규/특강)", ""))
                r["구분(🟢정규 / 🔵특강)"] = "🟢 정규" if "정규" in c_type_raw else "🔵 특강"

                inst_internal = r.get("_inst_internal_order")
                if inst_internal:
                    inst_total = sum(1 for x in printable_rows if x.get("강사명") == inst_name)
                    r["인쇄순서(강사내)"] = f"{inst_internal}/{inst_total}순위" if inst_total > 1 else "단독 1순위"
                else:
                    r["인쇄순서(강사내)"] = r.get("인쇄순서", "1순위")

                r["요일·시간"] = str(r.get("요일·시간 정렬기준", "") or r.get("수업시간", "") or "-")

            print_df = pd.DataFrame(printable_rows)

            # -------------------------------------------------------------
            # [Step 1] 원클릭 필터 & 빠른 검색 바 (상단 통합 박스)
            # -------------------------------------------------------------
            st.markdown("#### 🔍 Step 1. 원클릭 필터 & 빠른 검색 바")
            with st.container(border=True):
                col_f_grade, col_f_subj, col_f_search, col_f_btn = st.columns([1.1, 1.45, 1.3, 0.9])
                with col_f_grade:
                    st.markdown("**🎓 학년 빠른 선택**")
                    sel_grades = st.pills(
                        "학년 선택",
                        options=["전체", "고1", "고2", "고3·N수"],
                        selection_mode="multi",
                        default=["전체"],
                        key="tab5_pills_grade",
                        label_visibility="collapsed",
                    )
                with col_f_subj:
                    st.markdown("**📚 과목 빠른 선택**")
                    sel_subjects = st.pills(
                        "과목 선택",
                        options=["전체", "국어", "수학", "영어", "사탐/통사", "과탐/통과", "논술"],
                        selection_mode="multi",
                        default=["전체"],
                        key="tab5_pills_subject",
                        label_visibility="collapsed",
                    )
                with col_f_search:
                    st.markdown("**🔎 강사명 / 수강기호 검색**")
                    sym_search_kw = st.text_input(
                        "강사명/수강기호 검색",
                        placeholder="🔎 강사명 또는 수강기호 입력...",
                        key="tab5_sym_search_kw",
                        label_visibility="collapsed",
                    ).strip()
                with col_f_btn:
                    st.markdown("**원클릭 선택**")
                    col_b1, col_b2 = st.columns(2)
                    with col_b1:
                        btn_select_all = st.button("✅ 전체", key="tab5_btn_select_all", use_container_width=True, help="현재 필터링된 모든 강좌 선택")
                    with col_b2:
                        btn_clear_all = st.button("❎ 해제", key="tab5_btn_clear_all", use_container_width=True, help="모든 강좌 선택 해제")

            # 필터 적용
            mask = pd.Series([True] * len(print_df), index=print_df.index)
            if sel_grades and "전체" not in sel_grades:
                mask &= print_df.apply(
                    lambda r: match_grade_filter(r["학년"], r["RMS 강좌명"], sel_grades),
                    axis=1,
                )
            if sel_subjects and "전체" not in sel_subjects:
                expanded_sel_subjects: List[str] = []
                for s in sel_subjects:
                    if s == "사탐/통사":
                        expanded_sel_subjects.extend(["사회", "사회탐구", "통합사회", "한국사", "사탐"])
                    elif s == "과탐/통과":
                        expanded_sel_subjects.extend(["과학", "과학탐구", "통합과학", "물리", "화학", "생명", "지구", "과탐"])
                    else:
                        expanded_sel_subjects.append(s)
                mask &= print_df["과목"].apply(
                    lambda s: match_subject_filter(s, expanded_sel_subjects)
                )
            if sym_search_kw:
                mask &= (
                    print_df["수강기호"].str.contains(sym_search_kw, case=False, na=False)
                    | print_df["RMS 강좌명"].str.contains(sym_search_kw, case=False, na=False)
                    | print_df["강사명"].str.contains(sym_search_kw, case=False, na=False)
                )

            filtered_print_df = print_df[mask].reset_index(drop=True)

            cur_filters = (
                tuple(sel_grades or ()),
                tuple(sel_subjects or ()),
                sym_search_kw,
            )
            prev_filters = st.session_state.get("tab5_prev_filters")
            if prev_filters is None:
                st.session_state["tab5_prev_filters"] = cur_filters
            elif cur_filters != prev_filters:
                st.session_state["tab5_prev_filters"] = cur_filters
                if any(cur_filters) and (
                    ("전체" not in (sel_grades or ()))
                    or ("전체" not in (sel_subjects or ()))
                    or sym_search_kw
                ):
                    st.session_state["tab5_selected_ids"] = set(filtered_print_df["_row_id"].tolist())
                else:
                    st.session_state["tab5_selected_ids"] = set()
                st.session_state["tab5_editor_seed_ids"] = set(st.session_state["tab5_selected_ids"])
                st.session_state["tab5_editor_ver"] += 1
                st.session_state["tab5_show_preview"] = False

            if btn_select_all:
                st.session_state["tab5_selected_ids"].update(filtered_print_df["_row_id"].tolist())
                st.session_state["tab5_editor_seed_ids"] = set(st.session_state["tab5_selected_ids"])
                st.session_state["tab5_editor_ver"] += 1
                st.session_state["tab5_show_preview"] = False

            if btn_clear_all:
                st.session_state["tab5_selected_ids"].clear()
                st.session_state["tab5_editor_seed_ids"] = set()
                st.session_state["tab5_editor_ver"] += 1
                st.session_state["tab5_show_preview"] = False

            # -------------------------------------------------------------
            # [Step 2] 출력 옵션 & 실행 컨트롤 바 (눈에 확 띄는 상단 배치)
            # -------------------------------------------------------------
            st.markdown("#### ⚙️ Step 2. 출력 옵션 & 실행 컨트롤 바")
            selected_ids_set = st.session_state.get("tab5_selected_ids", set())
            selected_courses = [r for r in printable_rows if r["_row_id"] in selected_ids_set]
            n_sel_courses = len(selected_courses)
            n_reg = sum(1 for c in selected_courses if "정규" in str(c.get("구분(🟢정규 / 🔵특강)", c.get("강좌구분(정규/특강)", ""))))
            n_spec = n_sel_courses - n_reg
            n_insts = len({c.get("강사명") for c in selected_courses if c.get("강사명")})

            with st.container(border=True):
                col_opt_left, col_opt_mid, col_opt_right = st.columns([1.15, 1.55, 1.4])
                with col_opt_left:
                    st.markdown("**⚙️ 인쇄 설정**")
                    print_copies = int(
                        st.number_input(
                            "🔢 출력 부수 (각 N부씩)",
                            min_value=1,
                            max_value=100,
                            value=1,
                            step=1,
                            key="tab5_print_copies",
                            help="각 강사의 강의계획서 묶음(정규→특강 정렬 완료본)을 지정한 부수(N부)만큼 반복 출력합니다.",
                        )
                    )
                    prevent_duplex_overlap = st.checkbox(
                        "📎 복사기 양면·스테이플 최적화 (홀수 뒤 백지 추가)",
                        value=True,
                        key="tab5_duplex_blank",
                        help="동일 강사의 총 페이지 수가 홀수일 때 맨 뒤에 백지를 1장 자동 추가하여 다음 강사 강좌가 뒷면에 인쇄되지 않게 방지합니다.",
                    )
                    collate_choice = st.radio(
                        "📑 정렬 방식",
                        options=[
                            "강사 묶음별 연속 반복 [[강사A]×N ➔ [강사B]×N]",
                            "전체 세트별 반복 [(A+B)×1세트 ➔ 2세트]",
                        ],
                        index=0,
                        key="tab5_collate_mode",
                        label_visibility="collapsed",
                    )
                    collate_mode = "per_set" if collate_choice.startswith("전체") else "per_instructor"

                with col_opt_mid:
                    if n_sel_courses > 0:
                        printable_cnt, total_out_pages = calculate_merged_pdf_stats(
                            print_pdf_bytes,
                            selected_courses,
                            copies=print_copies,
                            prevent_duplex_overlap=prevent_duplex_overlap,
                            include_exposure=include_exposure_flag,
                        )
                        duplex_text = " (양면 백지 최적화 적용)" if prevent_duplex_overlap else ""
                        st.markdown(
                            f"""
                            <div style="background: linear-gradient(135deg, #1e3a8a 0%, #2563eb 100%); color: #ffffff; padding: 14px 18px; border-radius: 10px; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.1); margin-top: 4px;">
                                <div style="font-size: 0.8rem; text-transform: uppercase; letter-spacing: 0.5px; opacity: 0.9;">실시간 인쇄 현황 요약</div>
                                <div style="font-size: 1.15rem; font-weight: 800; margin: 4px 0;">
                                    선택 강사 <span style="color:#fde047;">{n_insts}명</span> | 강좌 <span style="color:#fde047;">{n_sel_courses}건</span> (정규 {n_reg} / 특강 {n_spec})
                                </div>
                                <div style="font-size: 0.95rem; font-weight: 600; opacity: 0.95;">
                                    각 {print_copies}부 ➔ <span style="color:#fca5a5; font-size:1.15rem; font-weight:800;">총 {total_out_pages}페이지</span> 출력 예정{duplex_text}
                                </div>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )
                    else:
                        printable_cnt, total_out_pages = 0, 0
                        st.markdown(
                            """
                            <div style="background: #f8fafc; border: 1.5px dashed #cbd5e1; border-radius: 10px; padding: 22px 18px; text-align: center; color: #64748b; font-size: 0.95rem; font-weight: 600; margin-top: 4px;">
                                👈 출력할 강좌를 선택해 주세요<br>
                                <span style="font-size: 0.82rem; font-weight: 400; color: #94a3b8;">(상단 전체 버튼 또는 하단 표 체크박스)</span>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )

                with col_opt_right:
                    if n_sel_courses > 0:
                        sel_sig = "|".join(c["_row_id"] for c in selected_courses)
                        merged_cache_key = f"{pdf_files_hash}|{sel_sig}|{print_copies}|{collate_mode}|{prevent_duplex_overlap}|{include_exposure_flag}"
                        merged_pdf_bytes = build_merged_pdf_cached(
                            print_pdf_bytes,
                            selected_courses,
                            cache_key=merged_cache_key,
                            copies=print_copies,
                            collate_mode=collate_mode,
                            prevent_duplex_overlap=prevent_duplex_overlap,
                            include_exposure=include_exposure_flag,
                        )
                        zip_repeat_in_file = st.checkbox(
                            "ZIP 내 파일에도 N부 수록",
                            value=False,
                            key="tab5_zip_repeat_copies",
                            help="체크 시 강사별 개별 묶음 PDF 파일(.zip) 내부에도 지정한 N부만큼 페이지를 반복 생성합니다.",
                        )
                        zip_cache_key = f"{pdf_files_hash}|{sel_sig}|{print_copies}|{zip_repeat_in_file}|{prevent_duplex_overlap}|{include_exposure_flag}"
                        zip_pdfs_bytes = build_individual_zip_cached(
                            print_pdf_bytes,
                            selected_courses,
                            cache_key=zip_cache_key,
                            copies=print_copies,
                            repeat_in_file=zip_repeat_in_file,
                            prevent_duplex_overlap=prevent_duplex_overlap,
                            include_exposure=include_exposure_flag,
                        )

                        now_tag = datetime.now().strftime("%m%d_%H%M")
                        first_inst = selected_courses[0].get("강사명", "선택강좌")
                        file_tag = first_inst if len({c.get("강사명") for c in selected_courses}) == 1 else f"강사{n_insts}명묶음_{len(selected_courses)}강좌"

                        btn_preview_print = st.button(
                            "🖨️ 화면 미리보기 & 바로 인쇄",
                            use_container_width=True,
                            key="tab5_btn_preview_print",
                            help="강사 묶음(정규→특강) × N부 순서로 브라우저 인쇄 창을 바로 띄웁니다.",
                        )
                        if btn_preview_print:
                            st.session_state["tab5_show_preview"] = True
                            st.session_state["tab5_auto_print"] = True

                        st.download_button(
                            label="📎 복사기 스테이플용 강사별 PDF (.zip)",
                            data=zip_pdfs_bytes,
                            file_name=f"러셀대치_강사별스테이플묶음_{file_tag}_{now_tag}.zip",
                            mime="application/zip",
                            type="primary",
                            use_container_width=True,
                            key="tab5_btn_download_split_zip",
                            help="복합기/아크로뱃에서 일괄 인쇄 시 '파일 1개(강사 1명 묶음)당 스테이플 1번'씩 자동 철해집니다.",
                        )
                        st.download_button(
                            label="📥 전체 통합 PDF 다운로드",
                            data=merged_pdf_bytes,
                            file_name=f"러셀대치_강의계획서통합_{file_tag}_{print_copies}부_{now_tag}.pdf",
                            mime="application/pdf",
                            use_container_width=True,
                            key="tab5_btn_download_merged_pdf",
                        )
                    else:
                        st.info("👆 강좌를 선택하면 3대 출력 버튼이 즉시 활성화됩니다.")

            # -------------------------------------------------------------
            # [Step 3] 인쇄 묶음 & 스테이플 경계 한눈에 보기 표 (st.data_editor)
            # -------------------------------------------------------------
            st.markdown("#### 📋 Step 3. 인쇄 묶음 & 스테이플 경계 한눈에 보기 표")
            st.caption(
                f"필터링된 강좌: **{len(filtered_print_df)}건** (전체 {len(print_df)}건 중) — "
                f"동일 강사 내 **`[1순위: 🟢 정규(빠른 요일·시간) ➔ 2순위: 🔵 특강(빠른 요일·시간)]`** 순으로 자동 정렬되어 있습니다."
            )

            if filtered_print_df.empty:
                st.info("선택한 필터 조건에 해당하는 강좌가 없습니다.")
            else:
                editor_df = filtered_print_df.copy()
                editor_df.insert(0, "출력선택", editor_df["_row_id"].isin(st.session_state["tab5_editor_seed_ids"]))
                editor_df = editor_df.set_index("_row_id")

                display_cols = [
                    "출력선택",
                    "강사 묶음 순번",
                    "인쇄순서(강사내)",
                    "구분(🟢정규 / 🔵특강)",
                    "학년",
                    "과목",
                    "강사명",
                    "수강기호",
                    "요일·시간",
                    "RMS 강좌명",
                    "PDF 페이지",
                    "묶음 총페이지(스테이플 단위)",
                ]

                for col in display_cols:
                    if col not in editor_df.columns:
                        editor_df[col] = "-"

                edited_view = st.data_editor(
                    editor_df[display_cols],
                    use_container_width=True,
                    hide_index=True,
                    disabled=[c for c in display_cols if c != "출력선택"],
                    column_config={
                        "출력선택": st.column_config.CheckboxColumn("✓ 출력선택", default=False),
                        "강사 묶음 순번": st.column_config.TextColumn("강사 묶음 순번", width="medium"),
                        "인쇄순서(강사내)": st.column_config.TextColumn("인쇄순서(강사내)", width="small"),
                        "구분(🟢정규 / 🔵특강)": st.column_config.TextColumn("구분", width="small"),
                        "학년": st.column_config.TextColumn("학년", width="small"),
                        "과목": st.column_config.TextColumn("과목", width="small"),
                        "강사명": st.column_config.TextColumn("강사명", width="small"),
                        "수강기호": st.column_config.TextColumn("수강기호", width="medium"),
                        "요일·시간": st.column_config.TextColumn("요일·시간", width="medium"),
                        "RMS 강좌명": st.column_config.TextColumn("RMS 강좌명", width="large"),
                        "PDF 페이지": st.column_config.TextColumn("PDF 페이지", width="small"),
                        "묶음 총페이지(스테이플 단위)": st.column_config.TextColumn("묶음 총페이지(스테이플)", width="medium"),
                    },
                    key=f"tab5_data_editor_{st.session_state['tab5_editor_ver']}",
                )

                visible_ids = set(filtered_print_df["_row_id"].tolist())
                checked_visible_ids = set(edited_view.index[edited_view["출력선택"] == True].tolist())
                st.session_state["tab5_selected_ids"] = (
                    (st.session_state["tab5_selected_ids"] - visible_ids) | checked_visible_ids
                )

            # 노출용 토글
            st.checkbox(
                "'노출용' 수강기호 강좌도 목록에 표시 (기본: 제외됨)",
                value=False,
                key="tab5_include_exposure",
                help="기본적으로 수강기호에 '노출용'이 포함된 행은 인쇄 대상에서 원천 제외됩니다. 확인용으로만 체크하세요.",
            )

            # 인쇄 미리보기 렌더링
            if st.session_state.get("tab5_show_preview", False) and n_sel_courses > 0:
                st.markdown("---")
                should_auto_print = st.session_state.pop("tab5_auto_print", False)
                preview_html = generate_pdf_preview_html(
                    merged_pdf_bytes,
                    title=f"강사별 묶음 강의계획서 인쇄 미리보기 ({n_insts}명 묶음 / {printable_cnt}강좌 × 각 {print_copies}부 = 총 {total_out_pages}p)",
                    height=720,
                    auto_print=should_auto_print,
                )
                components.html(preview_html, height=790, scrolling=False)


# =========================================================================
# Tab 3: 🗓️ 한눈에 보기 자동생성 (중철·시간표 & 정밀검수)
# =========================================================================
with tab3:
    st.markdown(
        f"### 🗓️ 한눈에 보기 (중철 4p · 시간표 1p) 자동생성 및 정밀 크로스체크 "
        f"<span style='background:#eff6ff; color:#1d4ed8; border:1px solid #93c5fd; font-size:0.8rem; font-weight:700; padding:3px 9px; border-radius:6px; vertical-align:middle; margin-left:6px;'>🚀 {APP_VERSION} ({BUILD_DATE} 신규 탑재)</span>",
        unsafe_allow_html=True,
    )
    st.caption(
        "**[한눈에 보기 양식 100% 보존 자동화]** ① `templates/` 원본 서식(폰트, 표, 테두리, 배경색) 100% 유지 · "
        "② RMS 강좌명 기반 자동 기입 (카테고리 대괄호 제거 옵션) · ③ 2월~ 상시 대응 월 타이틀 일괄 갱신 · "
        "④ 중철 4p(.pptx) + 시간표 1p(.xlsx) + PDF 자동 변환 · ⑤ 3자 정밀 크로스체크(Auto Cross-Check)"
    )

    if active_rms_df is None or active_rms_df.empty:
        st.info("💡 상단 업로드 영역에서 **RMS 수업목록 엑셀 파일(.xls, .xlsx)**을 업로드하면 한눈에 보기(중철 4p, 시간표 1p) 자동생성 및 정밀 크로스체크가 활성화됩니다.")
    else:
        # RMS 유효 강좌 수집 (판매중지/폐강/노출용 제외)
        pdf_lookup_map = _brochure_gen_mod.build_pdf_difficulty_map(syllabus_pdf_df)
        brochure_rms_rows: List[Dict[str, Any]] = []
        for idx_r, r_item in active_rms_df.iterrows():
            sym_v = str(r_item.get("수강기호", "") or "").strip()
            title_v = str(r_item.get("강좌명", "") or r_item.get("RMS 강좌명", "") or "").strip()
            if is_exposure_course(sym_v, title_v):
                continue
            if any(k in title_v for k in ["판매중지", "폐강"]):
                continue
            if _brochure_gen_mod.is_split_group_sub_course(sym_v, title_v):
                continue

            title_v = _brochure_gen_mod.clean_split_group_name(title_v)
            sym_v = _brochure_gen_mod.clean_split_group_name(sym_v)

            c_code = str(r_item.get("강좌코드", "") or f"rms_{idx_r}").strip()
            subj_v = str(r_item.get("과목", "") or "").strip()
            inst_v = str(r_item.get("강사", "") or r_item.get("강사명", "") or "").strip()
            grade_v = str(r_item.get("학년", "") or "").strip()
            sched_v = str(r_item.get("간결수업시간", "") or r_item.get("표준수업시간", "") or r_item.get("수업시간", "") or "").strip()
            start_v = str(r_item.get("개강일", "") or "").strip()
            end_v = str(r_item.get("종강일", "") or "").strip()
            rounds_v = r_item.get("회차", 4)
            fee_v = r_item.get("수강료", 0)
            diff_v = _brochure_gen_mod.match_course_difficulty(inst_v, title_v, pdf_lookup_map)

            brochure_rms_rows.append(
                {
                    "강좌코드": c_code,
                    "수강기호": sym_v,
                    "과목": subj_v,
                    "강사명": inst_v,
                    "학년": grade_v,
                    "RMS 강좌명": title_v,
                    "강좌명": title_v,
                    "난이도": diff_v,
                    "수업시간": sched_v,
                    "개강일": start_v,
                    "종강일": end_v,
                    "회차": rounds_v,
                    "수강료": fee_v,
                }
            )

        detected_m_num, detected_m_str = detect_dominant_month(active_rms_df, brochure_rms_rows)

        with st.container(border=True):
            col_b_m, col_b_g, col_b_opt, col_b_act = st.columns([1.1, 1.25, 1.65, 1.1])
            with col_b_m:
                month_options = [f"{i}월" for i in range(1, 13)]
                def_m_idx = (detected_m_num - 1) if (1 <= detected_m_num <= 12) else 1
                sel_brochure_month = st.selectbox(
                    "📅 대상 개강월 선택",
                    options=month_options,
                    index=def_m_idx,
                    key="brochure_sel_month",
                    help="RMS 개강일에서 가장 많이 감지된 월이 기본 선택됩니다.",
                )
            with col_b_g:
                sel_brochure_grade = st.radio(
                    "🎓 대상 학년 양식",
                    options=[
                        "고3/N수 (중철 4p + 시간표 1p)",
                        "고1,2 (시간표 1p)",
                        "전체 (고3/N수 & 고1,2 일괄 생성)",
                    ],
                    index=0,
                    key="brochure_sel_grade",
                )
            with col_b_opt:
                st.markdown("**⚙️ 서식 기입 옵션**")
                opt_keep_brackets = st.checkbox(
                    "대괄호 포함 원본 RMS 강좌명 그대로 넣기",
                    value=False,
                    key="brochure_keep_brackets",
                    help="체크 해제 시 [정규], [특강], [윈터특강] 등 선두 분류 대괄호 태그를 깔끔하게 제거하고 본문 강좌명만 표에 기입합니다.",
                )
                opt_convert_pdf = st.checkbox(
                    "PDF 고화질 자동 변환 (Office COM)",
                    value=True,
                    key="brochure_convert_pdf",
                    help="체크 시 로컬 PowerPoint 및 Excel COM을 호출하여 고화질 PDF 파일도 함께 생성합니다.",
                )
            with col_b_act:
                st.markdown("&nbsp;")
                btn_run_brochure = st.button(
                    "🚀 한눈에 보기 생성",
                    type="primary",
                    use_container_width=True,
                    key="brochure_btn_generate",
                )

        if "brochure_custom_edits" not in st.session_state:
            st.session_state["brochure_custom_edits"] = {}

        # 실행 트리거 (버튼 클릭 또는 이미 생성된 세션 상태 유지)
        if btn_run_brochure or "brochure_pptx_bytes" in st.session_state or "brochure_xlsx_bytes" in st.session_state or "brochure_xlsx_g12_bytes" in st.session_state:
            if btn_run_brochure:
                with st.spinner("⏳ 한눈에 보기(중철 4p PPTX & 시간표 1p XLSX) 대상 학년별 서식을 100% 보존하여 자동 생성 중..."):
                    pptx_tmpl = "templates/고3,N수_1월 한눈에 보기 중철_1112.pptx"
                    xlsx_tmpl = "templates/고1,2 시간표 한눈에 보기.xlsx"

                    target_is_all = "전체" in sel_brochure_grade
                    target_is_g3 = ("고3" in sel_brochure_grade) or target_is_all
                    target_is_g12 = ("고1,2" in sel_brochure_grade) or target_is_all

                    gen_pptx_bytes = None
                    gen_xlsx_bytes = None
                    gen_xlsx_g12_bytes = None
                    all_warnings = []

                    if target_is_g3:
                        gen_pptx_bytes = generate_booklet_pptx(
                            pptx_tmpl,
                            brochure_rms_rows,
                            target_month=sel_brochure_month,
                            strip_brackets=(not opt_keep_brackets),
                            target_grade="고3",
                            custom_edits=st.session_state["brochure_custom_edits"],
                        )
                        gen_xlsx_bytes, warns_g3 = generate_timetable_xlsx(
                            xlsx_tmpl,
                            brochure_rms_rows,
                            target_month=sel_brochure_month,
                            strip_brackets=(not opt_keep_brackets),
                            target_grade="고3",
                            custom_edits=st.session_state["brochure_custom_edits"],
                        )
                        all_warnings.extend(warns_g3)

                    if target_is_g12:
                        gen_xlsx_g12_bytes, warns_g12 = generate_timetable_xlsx(
                            xlsx_tmpl,
                            brochure_rms_rows,
                            target_month=sel_brochure_month,
                            strip_brackets=(not opt_keep_brackets),
                            target_grade="고1,2",
                            custom_edits=st.session_state["brochure_custom_edits"],
                        )
                        all_warnings.extend(warns_g12)

                    gen_pptx_pdf_bytes = None
                    gen_xlsx_pdf_bytes = None
                    gen_xlsx_g12_pdf_bytes = None
                    if opt_convert_pdf:
                        with st.spinner("📄 Office COM 엔진으로 고화질 PDF 변환 중..."):
                            if gen_pptx_bytes:
                                gen_pptx_pdf_bytes = convert_office_to_pdf_com(gen_pptx_bytes, "pptx")
                            if gen_xlsx_bytes:
                                gen_xlsx_pdf_bytes = convert_office_to_pdf_com(gen_xlsx_bytes, "xlsx")
                            if gen_xlsx_g12_bytes:
                                gen_xlsx_g12_pdf_bytes = convert_office_to_pdf_com(gen_xlsx_g12_bytes, "xlsx")

                    cc_target_g = "전체" if target_is_all else ("고3" if target_is_g3 else "고1,2")
                    cc_summary, cc_df = run_brochure_crosscheck(
                        brochure_rms_rows,
                        target_month=sel_brochure_month,
                        target_grade=cc_target_g,
                        custom_edits=st.session_state["brochure_custom_edits"],
                        overflow_warnings=all_warnings,
                    )

                    st.session_state["brochure_pptx_bytes"] = gen_pptx_bytes
                    st.session_state["brochure_xlsx_bytes"] = gen_xlsx_bytes
                    st.session_state["brochure_xlsx_g12_bytes"] = gen_xlsx_g12_bytes
                    st.session_state["brochure_pptx_pdf_bytes"] = gen_pptx_pdf_bytes
                    st.session_state["brochure_xlsx_pdf_bytes"] = gen_xlsx_pdf_bytes
                    st.session_state["brochure_xlsx_g12_pdf_bytes"] = gen_xlsx_g12_pdf_bytes
                    st.session_state["brochure_cc_summary"] = cc_summary
                    st.session_state["brochure_cc_df"] = cc_df
                    st.session_state["brochure_warnings"] = all_warnings

            b_pptx = st.session_state.get("brochure_pptx_bytes")
            b_xlsx = st.session_state.get("brochure_xlsx_bytes")
            b_xlsx_g12 = st.session_state.get("brochure_xlsx_g12_bytes")
            b_pptx_pdf = st.session_state.get("brochure_pptx_pdf_bytes")
            b_xlsx_pdf = st.session_state.get("brochure_xlsx_pdf_bytes")
            b_xlsx_g12_pdf = st.session_state.get("brochure_xlsx_g12_pdf_bytes")
            cc_summary = st.session_state.get("brochure_cc_summary", {})
            cc_df = st.session_state.get("brochure_cc_df", pd.DataFrame())
            warnings = st.session_state.get("brochure_warnings", [])

            now_tag = datetime.now().strftime("%m%d_%H%M")
            g_tag = "고3N수" if "고3" in sel_brochure_grade else ("고1고2" if "고1,2" in sel_brochure_grade else "전학년")

            # -------------------------------------------------------------
            # 다운로드 섹션
            # -------------------------------------------------------------
            st.markdown(f"#### 📥 1. {sel_brochure_month} 한눈에 보기 완성 파일 다운로드")
            with st.container(border=True):
                col_d1, col_d2, col_d3 = st.columns([1.3, 1.3, 1.4])
                with col_d1:
                    st.markdown("**📊 고3/N수 중철 4p 브로슈어**")
                    if b_pptx:
                        st.download_button(
                            label="📊 고3 중철 4p (.pptx) 다운로드",
                            data=b_pptx,
                            file_name=f"러셀대치_{sel_brochure_month}_한눈에보기_중철4p_고3N수_{now_tag}.pptx",
                            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                            use_container_width=True,
                            key="brochure_dl_pptx",
                        )
                    if b_pptx_pdf:
                        st.download_button(
                            label="📄 고3 중철 4p (.pdf) 다운로드",
                            data=b_pptx_pdf,
                            file_name=f"러셀대치_{sel_brochure_month}_한눈에보기_중철4p_고3N수_{now_tag}.pdf",
                            mime="application/pdf",
                            use_container_width=True,
                            key="brochure_dl_pptx_pdf",
                        )
                    elif not b_pptx:
                        st.caption("ℹ️ 중철 4p 양식은 고3/N수 대상 강좌에 제공됩니다.")

                with col_d2:
                    st.markdown("**🗓️ 시간표 1p 그리드 (대상별)**")
                    if b_xlsx:
                        st.download_button(
                            label="🗓️ [고3/N수] 시간표 1p (.xlsx)",
                            data=b_xlsx,
                            file_name=f"러셀대치_{sel_brochure_month}_시간표한눈에보기_1p_고3N수_{now_tag}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="brochure_dl_xlsx_g3",
                        )
                    if b_xlsx_pdf:
                        st.download_button(
                            label="📄 [고3/N수] 시간표 1p (.pdf)",
                            data=b_xlsx_pdf,
                            file_name=f"러셀대치_{sel_brochure_month}_시간표한눈에보기_1p_고3N수_{now_tag}.pdf",
                            mime="application/pdf",
                            use_container_width=True,
                            key="brochure_dl_xlsx_pdf_g3",
                        )
                    if b_xlsx_g12:
                        st.download_button(
                            label="🗓️ [고1,2] 시간표 1p (.xlsx)",
                            data=b_xlsx_g12,
                            file_name=f"러셀대치_{sel_brochure_month}_시간표한눈에보기_1p_고1고2_{now_tag}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="brochure_dl_xlsx_g12",
                        )
                    if b_xlsx_g12_pdf:
                        st.download_button(
                            label="📄 [고1,2] 시간표 1p (.pdf)",
                            data=b_xlsx_g12_pdf,
                            file_name=f"러셀대치_{sel_brochure_month}_시간표한눈에보기_1p_고1고2_{now_tag}.pdf",
                            mime="application/pdf",
                            use_container_width=True,
                            key="brochure_dl_xlsx_pdf_g12",
                        )

                with col_d3:
                    st.markdown("**📦 전체 패키지 일괄 다운로드**")
                    zip_buf = io.BytesIO()
                    import zipfile
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        if b_pptx:
                            zf.writestr(f"러셀대치_{sel_brochure_month}_한눈에보기_중철4p_고3N수.pptx", b_pptx)
                        if b_pptx_pdf:
                            zf.writestr(f"러셀대치_{sel_brochure_month}_한눈에보기_중철4p_고3N수.pdf", b_pptx_pdf)
                        if b_xlsx:
                            zf.writestr(f"러셀대치_{sel_brochure_month}_시간표한눈에보기_1p_고3N수.xlsx", b_xlsx)
                        if b_xlsx_pdf:
                            zf.writestr(f"러셀대치_{sel_brochure_month}_시간표한눈에보기_1p_고3N수.pdf", b_xlsx_pdf)
                        if b_xlsx_g12:
                            zf.writestr(f"러셀대치_{sel_brochure_month}_시간표한눈에보기_1p_고1고2.xlsx", b_xlsx_g12)
                        if b_xlsx_g12_pdf:
                            zf.writestr(f"러셀대치_{sel_brochure_month}_시간표한눈에보기_1p_고1고2.pdf", b_xlsx_g12_pdf)

                    st.download_button(
                        label="📦 한눈에 보기 전체 패키지 (.zip)",
                        data=zip_buf.getvalue(),
                        file_name=f"러셀대치_{sel_brochure_month}_한눈에보기_전체패키지_{g_tag}_{now_tag}.zip",
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                        key="brochure_dl_zip",
                        help="중철 4p PPTX/PDF 및 시간표 1p XLSX/PDF가 모두 포함된 통합 압축파일입니다.",
                    )

            # -------------------------------------------------------------
            # Auto Cross-Check (정밀 검수) 섹션
            # -------------------------------------------------------------
            st.markdown(f"#### 🔍 2. RMS ↔ 한눈에 보기 3자 정합성 크로스체크 (Auto Cross-Check)")
            tot_cnt = cc_summary.get("total_valid_courses", 0)
            perf_cnt = cc_summary.get("perfect_match_count", 0)
            chk_cnt = cc_summary.get("need_check_count", 0)
            err_cnt = cc_summary.get("mismatch_error_count", 0)

            st.markdown(
                f"""
                <div style="background:#f8fafc; border:1.5px solid #3b82f6; border-radius:10px; padding:12px 18px; margin:8px 0 14px 0; font-size:1.0rem; font-weight:700;">
                    📊 [크로스체크 결과] 대상 강좌 총 <span style="color:#1d4ed8;">{tot_cnt}건</span> |
                    🟢 양식 완벽 반영: <span style="color:#15803d;">{perf_cnt}건</span> |
                    🟡 난이도·세부과목 확인필요: <span style="color:#b45309;">{chk_cnt}건</span> |
                    🔴 누락·오류: <span style="color:#b91c1c;">{err_cnt}건</span>
                </div>
                """,
                unsafe_allow_html=True,
            )

            if not warnings:
                st.success("🎉 모든 강좌가 대상 학년별 템플릿 슬롯 한도 내에 완벽하게 배치되었습니다. (슬롯 초과 0건)")
            else:
                with st.expander(f"⚠️ 슬롯 용량 초과 경고 ({len(warnings)}건)", expanded=False):
                    for w in warnings:
                        st.warning(w)

            st.caption("💡 아래 표에서 **난이도**, **세부과목**, **구분**, **중철 표기명**을 직접 클릭하여 수정한 후, 하단의 `[🔄 표 수정사항 반영하여 즉시 재생성]` 버튼을 누르면 완성 파일에 즉시 반영됩니다.")

            if not cc_df.empty:
                cc_editor_df = cc_df.copy()
                if "강좌코드" in cc_editor_df.columns:
                    cc_editor_df = cc_editor_df.set_index("강좌코드")

                edited_cc = st.data_editor(
                    cc_editor_df,
                    use_container_width=True,
                    disabled=["검수상태", "학년", "양식반영", "과목", "강사명", "개강일·회차", "RMS 강좌명", "확인메모"],
                    column_config={
                        "검수상태": st.column_config.TextColumn("검수상태", width="medium"),
                        "학년": st.column_config.TextColumn("학년", width="small"),
                        "양식반영": st.column_config.TextColumn("양식반영", width="medium"),
                        "과목": st.column_config.TextColumn("과목", width="small"),
                        "강사명": st.column_config.TextColumn("강사명", width="small"),
                        "구분(정규/특강)": st.column_config.SelectboxColumn("구분", options=["🟢 정규", "🔵 특강"], width="small"),
                        "세부과목": st.column_config.TextColumn("세부과목", width="small"),
                        "난이도": st.column_config.TextColumn("난이도", width="small"),
                        "요일·시간": st.column_config.TextColumn("요일·시간", width="medium"),
                        "개강일·회차": st.column_config.TextColumn("개강일·회차", width="small"),
                        "RMS 강좌명": st.column_config.TextColumn("RMS 강좌명", width="large"),
                        "중철 표기명": st.column_config.TextColumn("중철 표기명", width="large"),
                        "확인메모": st.column_config.TextColumn("확인메모", width="medium"),
                    },
                    key="brochure_crosscheck_editor",
                )

                col_re1, col_re2 = st.columns([1.5, 3.5])
                with col_re1:
                    btn_reapply = st.button("🔄 표 수정사항 반영하여 즉시 재생성", type="primary", use_container_width=True, key="brochure_btn_reapply")
                if btn_reapply:
                    # 사용자 수정 셀 diff 저장
                    for c_code, r_data in edited_cc.iterrows():
                        diff_dict = {}
                        raw_type = str(r_data.get("구분(정규/특강)", ""))
                        if "특강" in raw_type:
                            diff_dict["구분"] = "특강"
                        elif "정규" in raw_type:
                            diff_dict["구분"] = "정규"

                        sub_val = str(r_data.get("세부과목", "")).strip()
                        if sub_val and sub_val != "⚠️ 입력확인":
                            diff_dict["세부과목"] = sub_val

                        diff_val = str(r_data.get("난이도", "")).strip()
                        if diff_val and diff_val != "⚠️ 입력확인":
                            diff_dict["난이도"] = diff_val

                        st.session_state["brochure_custom_edits"][str(c_code)] = diff_dict

                    st.toast("✅ 수정사항이 저장되었습니다. 한눈에 보기 파일을 다시 생성합니다.", icon="🔄")
                    st.rerun()


