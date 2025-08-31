"""
크림 검색 자동화 메인 실행 파일
"""

import asyncio
import sys
import logging
from utils import setup_logging
from automation import KreamSearchAutomation


async def main(excel_file: str, sheet_name: str, column_name: str) -> None:
    """
    메인 실행 함수
    Args:
        excel_file: 엑셀 파일 경로
        sheet_name: 시트명
        column_name: 읽을 열 이름
    """
    setup_logging()
    
    logger = logging.getLogger(__name__)
    logger.info("=" * 50)
    logger.info("크림 검색 자동화 프로그램 시작")
    logger.info(f"파일: {excel_file}, 시트: {sheet_name}, 열: {column_name}")
    logger.info("=" * 50)
    
    try:
        automation = KreamSearchAutomation(excel_file, sheet_name, column_name)
        await automation.run_automation()
        
        logger.info("프로그램 실행 완료")
        
    except Exception as e:
        logger.error(f"프로그램 실행 실패: {e}")
        raise


if __name__ == "__main__":
    # 명령행 인수 처리
    if len(sys.argv) != 4:
        print("사용법: python main.py <엑셀파일명> <시트명> <열이름>")
        print("예시: python main.py products.xlsx Sheet1 품번")
        sys.exit(1)
    
    excel_file = sys.argv[1]
    sheet_name = sys.argv[2]
    column_name = sys.argv[3]
    
    # 비동기 함수 실행
    asyncio.run(main(excel_file, sheet_name, column_name))
