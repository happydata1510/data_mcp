from typing import Any
import sqlite3
import pandas as pd
import os
from pathlib import Path
from mcp.server.fastmcp import FastMCP
import logging

# 로깅 설정 (STDIO 서버이므로 stderr 사용)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    handlers=[logging.StreamHandler()],
)
logger = logging.getLogger(__name__)

# FastMCP 서버 초기화
mcp = FastMCP("data-analysis")

# 프로젝트 루트 경로
PROJECT_ROOT = Path(__file__).parent
DB_PATH = PROJECT_ROOT / "databases"
RAW_DATA_PATH = PROJECT_ROOT / "raw_data"
EXPORT_PATH = PROJECT_ROOT / "exports"


# Helper 함수들
def get_db_connection(db_name: str):
    """데이터베이스 연결 생성"""
    db_file = DB_PATH / db_name
    return sqlite3.connect(db_file)


def execute_query(db_name: str, query: str) -> pd.DataFrame:
    """SQL 쿼리 실행 및 결과를 DataFrame으로 반환"""
    conn = get_db_connection(db_name)
    try:
        df = pd.read_sql_query(query, conn)
        return df
    finally:
        conn.close()


# Tool 1: 데이터베이스 목록 조회
@mcp.tool()
def list_databases() -> str:
    """사용 가능한 모든 데이터베이스 파일 목록을 반환합니다."""
    db_files = list(DB_PATH.glob("*.db"))
    if not db_files:
        return "데이터베이스 파일이 없습니다."

    db_list = [f"- {db.name}" for db in db_files]
    return "사용 가능한 데이터베이스:\n" + "\n".join(db_list)


# Tool 2: 테이블 목록 조회
@mcp.tool()
def list_tables(db_name: str) -> str:
    """특정 데이터베이스의 모든 테이블 목록을 반환합니다.

    Args:
        db_name: 데이터베이스 파일명 (예: sales.db)
    """
    conn = get_db_connection(db_name)
    try:
        cursor = conn.cursor()
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
        tables = cursor.fetchall()

        if not tables:
            return f"{db_name}에 테이블이 없습니다."

        table_list = [f"- {table[0]}" for table in tables]
        return f"{db_name}의 테이블:\n" + "\n".join(table_list)
    finally:
        conn.close()


# Tool 3: 테이블 구조 확인
@mcp.tool()
def describe_table(db_name: str, table_name: str) -> str:
    """테이블의 구조(컬럼명, 타입 등)를 반환합니다.

    Args:
        db_name: 데이터베이스 파일명 (예: sales.db)
        table_name: 테이블명
    """
    conn = get_db_connection(db_name)
    try:
        cursor = conn.cursor()
        cursor.execute(f"PRAGMA table_info({table_name});")
        columns = cursor.fetchall()

        if not columns:
            return f"테이블 '{table_name}'을 찾을 수 없습니다."

        result = f"테이블 '{table_name}' 구조:\n\n"
        for col in columns:
            result += f"- {col[1]} ({col[2]})"
            if col[5]:
                result += " [PRIMARY KEY]"
            if col[3]:
                result += " [NOT NULL]"
            result += "\n"

        return result
    finally:
        conn.close()


# Tool 4: SQL 쿼리 실행
@mcp.tool()
def run_query(db_name: str, query: str) -> str:
    """SQL 쿼리를 실행하고 결과를 반환합니다.

    Args:
        db_name: 데이터베이스 파일명 (예: sales.db)
        query: 실행할 SQL 쿼리
    """
    try:
        df = execute_query(db_name, query)

        if df.empty:
            return "쿼리 결과가 없습니다."

        # 결과를 문자열로 변환 (최대 100행)
        result = f"쿼리 결과 ({len(df)}행):\n\n"
        result += df.head(100).to_string(index=False)

        if len(df) > 100:
            result += f"\n\n... 그 외 {len(df) - 100}행 생략"

        return result
    except Exception as e:
        return f"쿼리 실행 중 오류 발생: {str(e)}"


# Tool 5: 엑셀 파일을 데이터베이스에 입력
@mcp.tool()
def import_excel_to_db(
    excel_file: str, db_name: str, table_name: str, sheet_name: str = None
) -> str:
    """엑셀 파일을 읽어서 데이터베이스 테이블로 저장합니다.

    Args:
        excel_file: 엑셀 파일명 (raw_data/excel/ 폴더 내)
        db_name: 저장할 데이터베이스 파일명
        table_name: 생성할 테이블명
        sheet_name: 시트명 (기본값: 첫 번째 시트)
    """
    try:
        # 엑셀 파일 읽기
        excel_path = RAW_DATA_PATH / "excel" / excel_file
        if not excel_path.exists():
            return f"파일을 찾을 수 없습니다: {excel_file}"

        df = pd.read_excel(excel_path, sheet_name=sheet_name or 0)

        # 데이터베이스에 저장
        conn = get_db_connection(db_name)
        df.to_sql(table_name, conn, if_exists="replace", index=False)
        conn.close()

        return f"성공: {len(df)}행이 {db_name}의 {table_name} 테이블에 저장되었습니다."
    except Exception as e:
        return f"파일 임포트 중 오류 발생: {str(e)}"


# Tool 6: CSV 파일을 데이터베이스에 입력
@mcp.tool()
def import_csv_to_db(csv_file: str, db_name: str, table_name: str) -> str:
    """CSV 파일을 읽어서 데이터베이스 테이블로 저장합니다.

    Args:
        csv_file: CSV 파일명 (raw_data/csv/ 폴더 내)
        db_name: 저장할 데이터베이스 파일명
        table_name: 생성할 테이블명
    """
    try:
        # CSV 파일 읽기
        csv_path = RAW_DATA_PATH / "csv" / csv_file
        if not csv_path.exists():
            return f"파일을 찾을 수 없습니다: {csv_file}"

        df = pd.read_csv(csv_path)

        # 데이터베이스에 저장
        conn = get_db_connection(db_name)
        df.to_sql(table_name, conn, if_exists="replace", index=False)
        conn.close()

        return f"성공: {len(df)}행이 {db_name}의 {table_name} 테이블에 저장되었습니다."
    except Exception as e:
        return f"파일 임포트 중 오류 발생: {str(e)}"


# Tool 7: 쿼리 결과를 CSV로 내보내기
@mcp.tool()
def export_query_to_csv(db_name: str, query: str, output_file: str) -> str:
    """SQL 쿼리 결과를 CSV 파일로 내보냅니다.

    Args:
        db_name: 데이터베이스 파일명
        query: 실행할 SQL 쿼리
        output_file: 저장할 CSV 파일명 (exports/ 폴더에 저장)
    """
    try:
        df = execute_query(db_name, query)

        if df.empty:
            return "내보낼 데이터가 없습니다."

        # CSV 파일로 저장
        output_path = EXPORT_PATH / output_file
        df.to_csv(output_path, index=False, encoding="utf-8-sig")

        return (
            f"성공: {len(df)}행이 {output_file}에 저장되었습니다.\n경로: {output_path}"
        )
    except Exception as e:
        return f"내보내기 중 오류 발생: {str(e)}"


# Tool 8: 데이터 요약 통계
@mcp.tool()
def get_data_summary(db_name: str, table_name: str) -> str:
    """테이블의 요약 통계를 반환합니다.

    Args:
        db_name: 데이터베이스 파일명
        table_name: 테이블명
    """
    try:
        query = f"SELECT * FROM {table_name}"
        df = execute_query(db_name, query)

        if df.empty:
            return "데이터가 없습니다."

        result = f"테이블 '{table_name}' 요약:\n\n"
        result += f"총 행 수: {len(df)}\n"
        result += f"총 열 수: {len(df.columns)}\n\n"
        result += "컬럼 목록:\n"
        for col in df.columns:
            result += f"- {col} ({df[col].dtype})\n"

        # 수치형 컬럼이 있으면 통계 추가
        numeric_cols = df.select_dtypes(include=["number"]).columns
        if len(numeric_cols) > 0:
            result += "\n수치형 컬럼 통계:\n"
            result += df[numeric_cols].describe().to_string()

        return result
    except Exception as e:
        return f"요약 통계 생성 중 오류 발생: {str(e)}"


# Tool 9: 테이블 생성
@mcp.tool()
def create_table(db_name: str, table_name: str, columns: str) -> str:
    """새로운 테이블을 생성합니다.

    Args:
        db_name: 데이터베이스 파일명
        table_name: 생성할 테이블명
        columns: 컬럼 정의 (예: "id INTEGER PRIMARY KEY, name TEXT, age INTEGER")
    """
    try:
        conn = get_db_connection(db_name)
        cursor = conn.cursor()

        query = f"CREATE TABLE IF NOT EXISTS {table_name} ({columns})"
        cursor.execute(query)
        conn.commit()
        conn.close()

        return f"테이블 '{table_name}'이 성공적으로 생성되었습니다."
    except Exception as e:
        return f"테이블 생성 중 오류 발생: {str(e)}"


# Tool 10: 데이터 삽입
@mcp.tool()
def insert_data(db_name: str, table_name: str, data: str) -> str:
    """테이블에 데이터를 삽입합니다.

    Args:
        db_name: 데이터베이스 파일명
        table_name: 테이블명
        data: 삽입할 데이터 (INSERT 구문의 VALUES 부분, 예: "('John', 30), ('Jane', 25)")
    """
    try:
        conn = get_db_connection(db_name)
        cursor = conn.cursor()

        query = f"INSERT INTO {table_name} VALUES {data}"
        cursor.execute(query)
        conn.commit()
        affected_rows = cursor.rowcount
        conn.close()

        return f"성공: {affected_rows}행이 삽입되었습니다."
    except Exception as e:
        return f"데이터 삽입 중 오류 발생: {str(e)}"


# 서버 실행
def main():
    # 필요한 폴더가 없으면 생성
    DB_PATH.mkdir(exist_ok=True)
    RAW_DATA_PATH.mkdir(exist_ok=True)
    (RAW_DATA_PATH / "excel").mkdir(exist_ok=True)
    (RAW_DATA_PATH / "csv").mkdir(exist_ok=True)
    (RAW_DATA_PATH / "pdf").mkdir(exist_ok=True)
    EXPORT_PATH.mkdir(exist_ok=True)

    logger.info("데이터 분석 MCP 서버를 시작합니다...")
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
