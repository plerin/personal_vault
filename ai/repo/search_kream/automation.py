"""
크림 검색 자동화 메인 모듈
"""

import asyncio
import logging
from excel_handler import ExcelColumnManager, ExcelDataHandler
from kream_searcher import KreamSearcher


class KreamSearchAutomation:
    """메인 자동화 클래스"""

    def __init__(self, excel_file: str, sheet_name: str, column_name: str):
        self.column_manager = ExcelColumnManager(excel_file, sheet_name)
        self.data_handler = ExcelDataHandler(excel_file, sheet_name)
        self.column_name = column_name
        self.kream_searcher = KreamSearcher()
        self.logger = logging.getLogger(f"{__name__}.KreamSearchAutomation")

    async def run_automation(self) -> None:
        """자동화 프로세스 실행"""
        try:
            self.logger.info("크림 검색 자동화 시작")

            # 결과 열 추가
            source_col, sales_status_col, trade_volume_col, interest_col, review_col = self.column_manager.add_result_columns(self.column_name)

            # 미검색 품번 데이터 읽기 (이미 검색된 상품 제외)
            product_codes_with_rows = self.data_handler.read_product_codes_with_status(self.column_name, sales_status_col)
            if not product_codes_with_rows:
                self.logger.warning("검색할 품번이 없습니다. (모든 상품이 이미 검색되었거나 검색할 상품이 없습니다)")
                return

            # 브라우저 초기화
            await self.kream_searcher.initialize_browser()

            # 상품 하나씩 검색하고 즉시 업데이트
            for i, (product_code, row_number) in enumerate(product_codes_with_rows, 1):
                self.logger.info(f"진행률: {i}/{len(product_codes_with_rows)} - {product_code} (행 {row_number})")
                
                # 상품 검색
                result = await self.kream_searcher.search_product(product_code)
                
                # 검색 결과 즉시 시트에 업데이트
                self.data_handler.update_single_search_result(result, row_number, source_col, sales_status_col, trade_volume_col, interest_col, review_col)
                
                # 요청 간 간격 유지
                if i < len(product_codes_with_rows):
                    await asyncio.sleep(1)
            
            # 브라우저 종료
            await self.kream_searcher.close_browser()
            self.logger.info("크림 검색 자동화 완료")

        except Exception as e:
            self.logger.error(f"자동화 프로세스 실행 중 오류: {e}")
            if self.kream_searcher.browser:
                await self.kream_searcher.close_browser()
            raise
