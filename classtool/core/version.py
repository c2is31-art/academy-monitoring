# -*- coding: utf-8 -*-
"""
메가스터디 러셀 대치학원 강의계획서 검수 시스템 버전 및 릴리스 메타데이터
수정 및 업데이트 시 이 파일의 정보를 갱신하여 UI 화면, 사이드바, 결과지 엑셀/CSV에 즉각 반영합니다.
"""

APP_VERSION = "v2.8.9"
BUILD_DATE = "2026-11-27 18:45"
RELEASE_NOTES = [
    "RMS 엑셀 파싱 안정성 극대화: 날짜/시간/바자관/강좌명 전 파서 함수에 스칼라 방어층(_ensure_scalar) 적용하여 'got Series' 오류 원천 차단",
    "PC 상주 백그라운드 구동 지원: run_background.vbs 및 PC부팅시_자동실행_등록.bat으로 24시간 무중단 로컬호스트 상주 환경 구축",
    "한눈에 보기 시간표(.xlsx) openpyxl 'MergedCell' object attribute 'value' is read-only 오류 원천 차단 (그리드 전역 안전 해제 & Safe Cell Set 엔진 적용)",
    "단과 통계(스냅샷 DB 취합/MoM 증감 분석) 잠정 삭제 및 3대 핵심 기능(정밀 검수 · 계획서 출력 · 한눈에 보기) 집중 인터페이스 전면 개편",
    "통합결과지 엑셀/TSV/화면 검수우선순위 셀 순서 전면 재배치: [기본식별] ➔ 1.강의명 ➔ 2.일정 및 회차 ➔ 3.시간(진행시간) ➔ 4.수강료 ➔ 5.T수(바자관) ➔ 6.오류내역 및 조치요약",
    "수업시간(3시간: 회당 8만원/4회 32만원 vs 3시간 30분: 회당 8.5만원/4회 34만원) 기준 수강료 단가 자동 검증 및 🚨 수강료 단가오류 적발 엔진 보존",
    "강의계획서 다매수 출력, 복사기 양면 인쇄용 강사별 홀수 묶음 뒤 백지 자동 삽입 및 정규 우선 정렬 로직 100% 정상 가동",
]


def get_version_info() -> dict:
    return {
        "version": APP_VERSION,
        "build_date": BUILD_DATE,
        "release_notes": RELEASE_NOTES,
        "badge_text": f"{APP_VERSION} ({BUILD_DATE} 최신 배포본)",
    }
