import os
import re
import csv
import json
from datetime import datetime, timezone, timedelta

import gspread
from google.oauth2.service_account import Credentials

# ==========================================
# 1. 설정 및 상수 정의
# ==========================================
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

SHEET_HEADERS = [
    "수집일시(KST)",
    "학원명",
    "분류",
    "노출출처",
    "상태",
    "제목",
    "원문링크",
    "정규화키",
]

KST = timezone(timedelta(hours=9))
LOCAL_CUMULATIVE_DB_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "competitor_cumulative_db.csv")

DEFAULT_LOCAL_KEY_FILES = [
    "service_account.json",
    "gcp_credentials.json",
    "google_credentials.json",
    "credentials.json",
]


# ==========================================
# 2. 정규화 및 인증 헬퍼
# ==========================================
def _fallback_normalize_title(text):
    if not text:
        return ""
    t = re.sub(r"https?://\S+", "", text)
    t = re.sub(r"\[.*?\]", "", t)
    t = re.sub(r"[^a-zA-Z0-9가-힣]", "", t)
    norm = t.lower().strip()
    if len(norm) < 2:
        t_fallback = re.sub(r"https?://\S+", "", text)
        t_fallback = re.sub(r"[^a-zA-Z0-9가-힣]", "", t_fallback).lower().strip()
        if t_fallback:
            return t_fallback
    return norm


def _load_credentials():
    """
    GitHub Actions 환경 변수(GCP_CREDENTIALS JSON 문자열) 또는
    로컬 서비스 계정 JSON 파일에서 Google Service Account Credentials 로드
    """
    raw_creds = os.environ.get("GCP_CREDENTIALS", "").strip()
    if raw_creds:
        # 환경 변수에 JSON 문자열이 들어온 경우
        if raw_creds.startswith("{"):
            creds_info = json.loads(raw_creds)
            if "private_key" in creds_info and isinstance(creds_info["private_key"], str):
                creds_info["private_key"] = creds_info["private_key"].replace("\\n", "\n")
            return Credentials.from_service_account_info(creds_info, scopes=SCOPES)
        # 환경 변수에 파일 경로가 들어온 경우
        if os.path.isfile(raw_creds):
            return Credentials.from_service_account_file(raw_creds, scopes=SCOPES)

    # 로컬 환경 변수 지정 경로 탐색
    for env_key in ("GCP_CREDENTIALS_FILE", "GOOGLE_APPLICATION_CREDENTIALS"):
        env_path = os.environ.get(env_key, "").strip()
        if env_path and os.path.isfile(env_path):
            return Credentials.from_service_account_file(env_path, scopes=SCOPES)

    # 프로젝트 루트 / academy_ops_hub / 현재 작업 디렉터리 내 기본 JSON 키 파일 탐색
    base_here = os.path.dirname(os.path.abspath(__file__))
    search_dirs = [
        base_here,
        os.path.join(base_here, "academy_ops_hub"),
        os.path.join(base_here, "academy_ops_hub", ".streamlit"),
        os.getcwd(),
    ]
    for base_dir in search_dirs:
        for fname in DEFAULT_LOCAL_KEY_FILES:
            candidate = os.path.join(base_dir, fname)
            if os.path.isfile(candidate):
                return Credentials.from_service_account_file(candidate, scopes=SCOPES)

    return None


def _open_worksheet(gc, sheet_key, worksheet_name=None):
    """
    Spreadsheet Key 또는 URL을 통해 대상 워크시트 열기
    """
    if sheet_key.startswith("http://") or sheet_key.startswith("https://"):
        spreadsheet = gc.open_by_url(sheet_key)
    else:
        spreadsheet = gc.open_by_key(sheet_key)

    if worksheet_name:
        try:
            return spreadsheet.worksheet(worksheet_name)
        except gspread.WorksheetNotFound:
            return spreadsheet.add_worksheet(title=worksheet_name, rows=1000, cols=len(SHEET_HEADERS))
    return spreadsheet.sheet1


def _ensure_headers_and_get_existing_keys(worksheet):
    """
    첫 번째 행에 헤더가 없으면 자동 생성하고,
    기존 시트에 등록된 (학원명, 정규화키) Set을 반환함
    """
    existing_values = worksheet.get_all_values()

    if not existing_values:
        worksheet.append_row(SHEET_HEADERS, value_input_option="USER_ENTERED")
        header_row = SHEET_HEADERS
        data_rows = []
    else:
        first_row = existing_values[0]
        has_header = ("학원명" in first_row and "정규화키" in first_row)
        if not has_header:
            if not any(cell.strip() for cell in first_row):
                worksheet.update("A1:H1", [SHEET_HEADERS])
                data_rows = existing_values[1:]
            else:
                worksheet.insert_row(SHEET_HEADERS, index=1, value_input_option="USER_ENTERED")
                data_rows = existing_values
            header_row = SHEET_HEADERS
        else:
            header_row = first_row
            data_rows = existing_values[1:]

    acad_idx = header_row.index("학원명") if "학원명" in header_row else 1
    norm_idx = header_row.index("정규화키") if "정규화키" in header_row else 7

    existing_keys = set()
    for row in data_rows:
        acad_val = row[acad_idx].strip() if len(row) > acad_idx else ""
        norm_val = row[norm_idx].strip() if len(row) > norm_idx else ""
        if acad_val and norm_val:
            existing_keys.add((acad_val, norm_val))

    return existing_keys


def _build_rows_to_append(results, existing_keys, timestamp_str, processed_results=None, prev_history=None):
    """
    수집 결과를 시트 행 형태로 변환하고 (학원명 + 정규화키) 중복을 제거함
    """
    rows = []

    if processed_results:
        source_map = processed_results
    else:
        source_map = {}
        prev_history = prev_history or {}
        for academy, items in results.items():
            is_error = items and any(
                ("수집 실패" in it if isinstance(it, str) else it.get("error", False))
                for it in items
            )
            if is_error:
                source_map[academy] = {"error": True, "items": []}
                continue

            prev_keys = set()
            for p_it in prev_history.get(academy, []):
                if isinstance(p_it, dict):
                    pk = p_it.get("norm_key") or _fallback_normalize_title(p_it.get("title", ""))
                    if pk:
                        prev_keys.add(pk)
                elif isinstance(p_it, str) and "수집 실패" not in p_it:
                    pk = _fallback_normalize_title(p_it)
                    if pk:
                        prev_keys.add(pk)

            acad_list = []
            for it in items:
                if isinstance(it, dict):
                    obj = dict(it)
                    if not obj.get("norm_key"):
                        obj["norm_key"] = _fallback_normalize_title(obj.get("title", ""))
                    obj["status"] = "new" if obj["norm_key"] not in prev_keys else "unchanged"
                    acad_list.append(obj)
                elif isinstance(it, str):
                    nk = _fallback_normalize_title(it)
                    acad_list.append({
                        "title": it[:100],
                        "norm_key": nk,
                        "source_badge": "[공지사항]",
                        "section": "event" if ("설명회" in it or "간담회" in it) else "notice",
                        "url": "",
                        "status": "new" if nk not in prev_keys else "unchanged",
                    })
            source_map[academy] = {"error": False, "items": acad_list}

    for academy, data in source_map.items():
        if data.get("error"):
            continue

        for item in data.get("items", []):
            title = (item.get("title") or "").strip()
            norm_key = (item.get("norm_key") or _fallback_normalize_title(title)).strip()
            if not academy or not norm_key:
                continue

            dedup_key = (academy.strip(), norm_key)
            if dedup_key in existing_keys:
                continue

            section_label = "설명회/간담회" if item.get("section") == "event" else "시간표/공지"
            source_badge = item.get("source_badge") or "[공지사항]"
            url = (item.get("url") or "").strip()

            status_raw = item.get("status")
            if status_raw == "new":
                status_label = "NEW"
            elif status_raw == "changed":
                status_label = "변경"
            else:
                status_label = "유지"

            rows.append([
                timestamp_str,
                academy.strip(),
                section_label,
                source_badge,
                status_label,
                title,
                url,
                norm_key,
            ])
            existing_keys.add(dedup_key)

    return rows


# ==========================================
# 3. 로컬 영구 누적 DB (CSV) & Google Sheets 누적 저장 진입점
# ==========================================
def log_results_to_local_db(
    results,
    prev_history=None,
    collection_time_kst=None,
    processed_results=None,
    db_path=None,
):
    """
    Google Sheets 연결 여부와 무관하게 로컬 영구 누적 DB(competitor_cumulative_db.csv)에
    (학원명, 정규화키) 중복 제거 후 신규 항목을 영구 누적(Append)합니다.
    """
    target_path = db_path or LOCAL_CUMULATIVE_DB_FILE
    now_kst = collection_time_kst or datetime.now(KST)
    timestamp_str = now_kst.strftime("%Y-%m-%d %H:%M:%S")

    existing_keys = set()
    file_exists = os.path.isfile(target_path) and os.path.getsize(target_path) > 0
    if file_exists:
        try:
            with open(target_path, "r", encoding="utf-8-sig", newline="") as fp:
                reader = csv.DictReader(fp)
                for row in reader:
                    acad = str(row.get("학원명", "")).strip()
                    nk = str(row.get("정규화키", "")).strip()
                    if acad and nk:
                        existing_keys.add((acad, nk))
        except Exception:
            pass

    rows_to_append = _build_rows_to_append(
        results=results,
        existing_keys=existing_keys,
        timestamp_str=timestamp_str,
        processed_results=processed_results,
        prev_history=prev_history,
    )

    if not file_exists:
        with open(target_path, "w", encoding="utf-8-sig", newline="") as fp:
            writer = csv.writer(fp)
            writer.writerow(SHEET_HEADERS)
            if rows_to_append:
                writer.writerows(rows_to_append)
    elif rows_to_append:
        with open(target_path, "a", encoding="utf-8-sig", newline="") as fp:
            writer = csv.writer(fp)
            writer.writerows(rows_to_append)

    print(f"💾 로컬 누적 DB({os.path.basename(target_path)}) 신규 {len(rows_to_append)}건 누적 저장 완료!")
    return len(rows_to_append)


def log_results_to_sheets(
    results,
    prev_history=None,
    collection_time_kst=None,
    processed_results=None,
    sheet_key=None,
    worksheet_name=None,
):
    """
    정제된 크롤링 결과를 Google Sheets에 누적 저장.
    인증 누락이나 API 일시적 오류가 발생하더라도 예외를 외부로 전파하지 않고 안전하게 격리함.
    """
    try:
        target_sheet_key = _resolve_target_sheet_key(sheet_key) or DEFAULT_COMPETITOR_SHEET_ID
        if not target_sheet_key:
            print("ℹ️ GOOGLE_SHEET_KEY 환경 변수가 설정되지 않아 Google Sheets 저장을 건너뜁니다.")
            return False

        credentials = _load_credentials()
        if credentials is None:
            print("ℹ️ Google 서비스 계정 인증 정보(GCP_CREDENTIALS 또는 로컬 JSON)가 없어 Google Sheets 저장을 건너뜁니다.")
            return False

        now_kst = collection_time_kst or datetime.now(KST)
        timestamp_str = now_kst.strftime("%Y-%m-%d %H:%M:%S")
        target_ws_name = worksheet_name or os.environ.get("GOOGLE_SHEET_WORKSHEET", "").strip() or None

        gc = gspread.authorize(credentials)
        worksheet = _open_worksheet(gc, target_sheet_key, worksheet_name=target_ws_name)

        existing_keys = _ensure_headers_and_get_existing_keys(worksheet)
        rows_to_append = _build_rows_to_append(
            results=results,
            existing_keys=existing_keys,
            timestamp_str=timestamp_str,
            processed_results=processed_results,
            prev_history=prev_history,
        )

        if rows_to_append:
            worksheet.append_rows(rows_to_append, value_input_option="USER_ENTERED")
            print(f"📊 Google Sheets에 신규/미등록 항목 {len(rows_to_append)}건 누적 저장 완료!")
        else:
            print("📊 Google Sheets에 새로 추가할 미등록 항목이 없습니다. (기존 중복 건너뜀)")

        return True

    except Exception as e:
        print(f"⚠️ Google Sheets 기록 중 오류 발생 (무시하고 계속 진행): {e}")
        return False


# ==========================================
# 4. 포털 [크롤링_설정마스터] 3개 시트 동적 로드
# ==========================================
SETTINGS_TAB_ACADEMIES = os.environ.get("SHEET_COMPETITOR_ACADEMIES", "설정_대상학원").strip()
SETTINGS_TAB_KEYWORDS = os.environ.get("SHEET_COMPETITOR_KEYWORDS", "설정_감시키워드").strip()
SETTINGS_TAB_RECIPIENTS = os.environ.get("SHEET_COMPETITOR_RECIPIENTS", "설정_메일수신자").strip()


def _is_row_active(val):
    s = str(val or "").strip().upper()
    return s in {"Y", "TRUE", "1", "YES", "활성", "ON"}


def _load_portal_local_master_fallback():
    """로컬 Ops Hub의 crawl_settings_master.json을 안전 폴백으로 읽습니다."""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    local_master = os.path.join(base_dir, "academy_ops_hub", "data", "competitor", "crawl_settings_master.json")
    if not os.path.isfile(local_master):
        return None
    try:
        with open(local_master, "r", encoding="utf-8") as fp:
            raw = json.load(fp) or {}
        raw_acad = raw.get("academies", [])
        raw_kw = raw.get("keywords", [])
        raw_rec = raw.get("recipients", [])
        academies = [
            {
                "active": _is_row_active(r.get("활성여부(Y/N)", "Y")),
                "academy": str(r.get("학원명", "")).strip(),
                "category": str(r.get("카테고리", "공지")).strip() or "공지",
                "url": str(r.get("수집URL", "")).strip(),
                "crawl_mode": str(r.get("크롤링방식", "Playwright")).strip() or "Playwright",
                "note": str(r.get("비고", "")).strip(),
            }
            for r in raw_acad
            if str(r.get("학원명", "")).strip() and str(r.get("수집URL", "")).strip()
        ]
        keywords = [
            {
                "active": _is_row_active(r.get("활성여부(Y/N)", "Y")),
                "keyword": str(r.get("키워드", "")).strip(),
                "importance": str(r.get("강조색상/중요도", "중")).strip() or "중",
                "note": str(r.get("비고", "")).strip(),
            }
            for r in raw_kw
            if str(r.get("키워드", "")).strip()
        ]
        recipients = [
            {
                "active": _is_row_active(r.get("활성여부(Y/N)", "Y")),
                "name": str(r.get("수신자명/직책", "")).strip(),
                "email": str(r.get("이메일주소", "")).strip(),
                "type": (str(r.get("수신유형", "TO")).strip().upper() or "TO"),
            }
            for r in raw_rec
            if "@" in str(r.get("이메일주소", "")).strip()
        ]
        return {"academies": academies, "keywords": keywords, "recipients": recipients}
    except Exception:
        return None


DEFAULT_COMPETITOR_SHEET_ID = "1yMra1ovWj7UtreiSskbCmZLMPQhT1YhdNaHxNhntf-o"


def _resolve_target_sheet_key(sheet_key=None):
    key = (sheet_key or os.environ.get("GOOGLE_SHEET_KEY", "") or os.environ.get("COMPETITOR_SHEET_ID", "")).strip()
    if key:
        return key
    base_dir = os.path.dirname(os.path.abspath(__file__))
    cfg_file = os.path.join(base_dir, "academy_ops_hub", "data", "competitor", "monitor_config.json")
    if os.path.isfile(cfg_file):
        try:
            with open(cfg_file, "r", encoding="utf-8") as fp:
                val = str((json.load(fp) or {}).get("sheet_id_or_url", "")).strip()
                if val:
                    return val
        except Exception:
            pass
    return DEFAULT_COMPETITOR_SHEET_ID


def load_crawler_master_settings(sheet_key=None):
    """
    Google Sheets 내 [설정_대상학원], [설정_감시키워드], [설정_메일수신자] 시트를 읽어
    main.py 및 notifier.py가 동적으로 참조할 수 있는 딕셔너리를 반환합니다.
    연결 정보 누락 또는 오류 시 로컬 crawl_settings_master.json -> 기본 설정으로 안전 폴백합니다.
    """
    try:
        target_sheet_key = _resolve_target_sheet_key(sheet_key)
        if not target_sheet_key:
            return _load_portal_local_master_fallback()

        credentials = _load_credentials()
        if credentials is None:
            return _load_portal_local_master_fallback()

        gc = gspread.authorize(credentials)
        if target_sheet_key.startswith("http://") or target_sheet_key.startswith("https://"):
            spreadsheet = gc.open_by_url(target_sheet_key)
        else:
            spreadsheet = gc.open_by_key(target_sheet_key)

        def _read_tab_dicts(tab_name):
            try:
                ws = spreadsheet.worksheet(tab_name)
                vals = ws.get_all_values()
            except Exception:
                return []
            if not vals or len(vals) <= 1:
                return []
            hdr = [str(h).strip() for h in vals[0]]
            out = []
            for r in vals[1:]:
                if not any(str(c).strip() for c in r):
                    continue
                padded = list(r[:len(hdr)]) + [""] * max(0, len(hdr) - len(r))
                out.append(dict(zip(hdr, padded)))
            return out

        raw_acad = _read_tab_dicts(SETTINGS_TAB_ACADEMIES)
        raw_kw = _read_tab_dicts(SETTINGS_TAB_KEYWORDS)
        raw_rec = _read_tab_dicts(SETTINGS_TAB_RECIPIENTS)

        academies = [
            {
                "active": _is_row_active(r.get("활성여부(Y/N)", "Y")),
                "academy": str(r.get("학원명", "")).strip(),
                "category": str(r.get("카테고리", "공지")).strip() or "공지",
                "url": str(r.get("수집URL", "")).strip(),
                "crawl_mode": str(r.get("크롤링방식", "Playwright")).strip() or "Playwright",
                "note": str(r.get("비고", "")).strip(),
            }
            for r in raw_acad
            if str(r.get("학원명", "")).strip() and str(r.get("수집URL", "")).strip()
        ]
        keywords = [
            {
                "active": _is_row_active(r.get("활성여부(Y/N)", "Y")),
                "keyword": str(r.get("키워드", "")).strip(),
                "importance": str(r.get("강조색상/중요도", "중")).strip() or "중",
                "note": str(r.get("비고", "")).strip(),
            }
            for r in raw_kw
            if str(r.get("키워드", "")).strip()
        ]
        recipients = [
            {
                "active": _is_row_active(r.get("활성여부(Y/N)", "Y")),
                "name": str(r.get("수신자명/직책", "")).strip(),
                "email": str(r.get("이메일주소", "")).strip(),
                "type": (str(r.get("수신유형", "TO")).strip().upper() or "TO"),
            }
            for r in raw_rec
            if "@" in str(r.get("이메일주소", "")).strip()
        ]
        return {"academies": academies, "keywords": keywords, "recipients": recipients}
    except Exception as exc:
        print(f"⚠️ 설정 마스터 시트 로드 실패 (로컬 마스터/기본 설정으로 폴백): {exc}")
        return _load_portal_local_master_fallback()


SEND_STATE_SHEET_TAB = "크롤링_발송상태"
SEND_STATE_HEADERS = ["발송일(KST)", "발송시각(KST)", "실행주체", "수신자수", "상태", "요약"]


def check_sheet_sent_today(today_str, sheet_key=None):
    """
    Google Sheets [크롤링_발송상태] 탭에서 금일(KST) 기발송 여부를 확인합니다.
    (로컬 PC와 GitHub Actions 간 실시간 1일 1회 중복 발송 차단 공유 락)
    """
    try:
        key_val = _resolve_target_sheet_key(sheet_key)
        creds = _load_credentials()
        if not key_val or not creds:
            return False, {}
        gc = gspread.authorize(creds)
        ws = _open_worksheet(gc, key_val, worksheet_name=SEND_STATE_SHEET_TAB)
        rows = ws.get_all_values()
        if not rows or len(rows) <= 1:
            return False, {}
        hdr = [str(c).strip() for c in rows[0]]
        for r in reversed(rows[1:]):
            padded = list(r) + [""] * max(0, len(hdr) - len(r))
            rec = dict(zip(hdr, padded))
            if str(rec.get("발송일(KST)", "")).strip() == str(today_str).strip() and str(rec.get("상태", "")).strip() == "sent":
                return True, {
                    "last_sent_date_kst": rec.get("발송일(KST)", ""),
                    "last_sent_at_kst": rec.get("발송시각(KST)", ""),
                    "trigger_source": rec.get("실행주체", "sheet_lock"),
                    "recipient_count": rec.get("수신자수", 0),
                    "status": "sent",
                    "summary": rec.get("요약", ""),
                }
    except Exception:
        pass
    return False, {}


def record_sheet_sent_today(today_str, sent_at_kst, trigger_source, recipient_count, summary="", sheet_key=None):
    """Google Sheets [크롤링_발송상태] 탭에 당일 발송 이력을 기록해 공유 락을 갱신합니다."""
    try:
        key_val = _resolve_target_sheet_key(sheet_key)
        creds = _load_credentials()
        if not key_val or not creds:
            return False
        gc = gspread.authorize(creds)
        ws = _open_worksheet(gc, key_val, worksheet_name=SEND_STATE_SHEET_TAB)
        rows = ws.get_all_values()
        if not rows:
            ws.update(range_name="A1:F1", values=[SEND_STATE_HEADERS], value_input_option="USER_ENTERED")
        elif [str(c).strip() for c in rows[0]] != SEND_STATE_HEADERS:
            ws.update(range_name="A1:F1", values=[SEND_STATE_HEADERS], value_input_option="USER_ENTERED")
        ws.append_row(
            [today_str, sent_at_kst, str(trigger_source), int(recipient_count), "sent", str(summary)],
            value_input_option="USER_ENTERED",
        )
        return True
    except Exception as exc:
        print(f"⚠️ Google Sheets 발송상태 공유 락 기록 실패 (로컬 JSON은 기록됨): {exc}")
        return False
