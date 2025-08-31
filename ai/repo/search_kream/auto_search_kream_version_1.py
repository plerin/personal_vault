"""
크림 사이트 검색 자동화 도구
시트 파일에서 품번을 읽어 크림 사이트에서 검색하고 결과를 시트에 기록
"""

import logging
import asyncio
from pathlib import Path
from typing import Optional, List
from dataclasses import dataclass

# import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill
from playwright.async_api import async_playwright, Page, Browser


@dataclass
class SearchResult:
    """검색 결과를 담는 데이터 클래스"""
    product_code: str
    found: bool
    product_img_status: Optional[str] = None
    error: Optional[str] = None


class ExcelHandler:
    """엑셀 파일 처리를 담당하는 클래스 (수정된 버전)"""

    def __init__(self, file_path: str, sheet_name: str):
        self.file_path = Path(file_path)
        self.sheet_name = sheet_name
        self.logger = logging.getLogger(f"{__name__}.ExcelHandler")

    def read_product_codes(self) -> List[str]:
        """
        시트에서 품번 데이터를 읽어오는 함수 (openpyxl 사용으로 수정)
        Returns:
            List[str]: 품번 리스트
        """
        try:
            self.logger.info(f"시트 파일 읽기 시작 (openpyxl): {self.file_path}, 시트: {self.sheet_name}")

            # ✅ openpyxl로 워크북 열기
            workbook = openpyxl.load_workbook(self.file_path)
            worksheet = workbook[self.sheet_name]

            # ✅ '품번' 열 찾기
            header_row = 1
            product_code_col = None
            for col in range(1, worksheet.max_column + 1):
                if worksheet.cell(header_row, col).value == '품번':
                    product_code_col = col
                    break
            
            if product_code_col is None:
                raise ValueError("'품번' 열을 찾을 수 없습니다.")

            # ✅ '품번' 열의 데이터 추출 (헤더 제외)
            product_codes = []
            for row in range(header_row + 1, worksheet.max_row + 1):
                cell_value = worksheet.cell(row, product_code_col).value
                # 빈 셀이나 None 값이 아닌 경우에만 추가
                if cell_value:
                    product_codes.append(str(cell_value).strip())

            self.logger.info(f"총 {len(product_codes)}개의 품번을 읽었습니다.")
            return product_codes

        except Exception as e:
            self.logger.error(f"시트 파일 읽기 실패: {e}")
            raise

    def update_search_results(self, search_results: List[SearchResult]) -> None:
        """
        검색 결과를 시트에 업데이트하는 함수
        Args:
            search_results: 검색 결과 리스트
        """
        try:
            self.logger.info("검색 결과를 시트에 업데이트 시작")

            # openpyxl로 워크북 열기
            workbook = openpyxl.load_workbook(self.file_path)
            worksheet = workbook[self.sheet_name]

            # 헤더 행 찾기
            header_row = 1
            product_code_col = None
            result_col = 7  # G열

            # 품번 열 찾기
            for col in range(1, worksheet.max_column + 1):
                if worksheet.cell(header_row, col).value == '품번':
                    product_code_col = col
                    break

            if product_code_col is None:
                raise ValueError("'품번' 열을 찾을 수 없습니다.")

            # 색상 정의
            gray_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
            yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

            self.logger.info(
                f"search_results : {search_results}"
            )
            # 각 검색 결과에 대해 시트 업데이트
            for result in search_results:
                # 해당 품번의 행 찾기
                for row in range(header_row + 1, worksheet.max_row + 1):
                    cell_value = worksheet.cell(row, product_code_col).value
                    if str(cell_value).strip() == result.product_code:
                        if result.found:
                            # 검색 결과 있음: 노란색 배경, G열에 데이터 입력
                            worksheet.cell(row, product_code_col).fill = yellow_fill
                            worksheet.cell(row, result_col).value = result.product_img_status
                            self.logger.info(f"품번 {result.product_code}: 검색 성공, 데이터 입력됨")
                        else:
                            # 검색 결과 없음: 회색 배경
                            worksheet.cell(row, product_code_col).fill = gray_fill
                            worksheet.cell(row, result_col).value = (
                                result.product_img_status
                            )
                            self.logger.info(f"품번 {result.product_code}: 검색 결과 없음")
                        break

            # 파일 저장
            workbook.save(self.file_path)
            self.logger.info("시트 업데이트 완료")

        except Exception as e:
            self.logger.error(f"시트 업데이트 실패: {e}")
            raise


class KreamSearcher:
    """크림 사이트 검색을 담당하는 클래스 (수정된 버전)"""

    def __init__(self):
        self.logger = logging.getLogger(f"{__name__}.KreamSearcher")
        self.browser: Optional[Browser] = None
        self.page: Optional[Page] = None

    async def initialize_browser(self) -> None:
        """브라우저 초기화"""
        try:
            self.logger.info("브라우저 초기화 시작")
            playwright = await async_playwright().start()
            self.browser = await playwright.chromium.launch(
                channel="chrome", # <--- 이 옵션을 추가하세요!
                headless=False, args=["--start-maximized"]
            )
            context = await self.browser.new_context(
                viewport={"width": 1920, "height": 1080}
                # user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
            )
            self.page = await context.new_page()
            self.logger.info("브라우저 초기화 완료")
        except Exception as e:
            self.logger.error(f"브라우저 초기화 실패: {e}")
            raise

    async def close_browser(self) -> None:
        """브라우저 종료"""
        if self.browser:
            await self.browser.close()
            self.logger.info("브라우저 종료 완료")

    # access_kream_site 메서드는 더 이상 필요 없으므로 삭제합니다.

    async def search_product(self, product_code: str) -> SearchResult:
        """
        크림 사이트에서 품번으로 제품을 검색하는 함수 (로직 순서 수정 버전)
        """
        try:
            self.logger.info(f"품번 '{product_code}' 검색 시작")

            search_url = f"https://kream.co.kr/search?keyword={product_code}"
            await self.page.goto(search_url, wait_until="networkidle") # networkidle로 변경하여 모든 리소스 로딩 대기

            result_area_selector = "div.search_result"
            await self.page.wait_for_selector(result_area_selector, timeout=10000)
            self.logger.info("검색 결과 영역 로딩 완료.")

            # 3. 검색 결과 확인 (수정된 로직)
            result_list_selector = "div.search_result_list"
            empty_result_selector = "p.nodata_main"

            # ✅ "결과 있음"을 먼저 확인합니다. 이것이 로직의 핵심입니다.
            result_list = await self.page.query_selector(result_list_selector)

            # Case 1: 검색 결과 목록(result_list)이 존재하는 경우
            if result_list:
                self.logger.info(f"품번 '{product_code}': 검색 결과 목록을 찾았습니다. 거래 내역을 확인합니다.")
                status_value_elements = await result_list.query_selector_all('div.status_value')

                if status_value_elements:
                    first_element = status_value_elements[0]
                    status_value = await first_element.inner_text()
                    self.logger.info(f"품번 '{product_code}': 검색 성공, status: {status_value}")
                    return SearchResult(
                        product_code=product_code,
                        found=True,
                        product_img_status=status_value,
                    )
                else:
                    self.logger.info(f"품번 '{product_code}': 검색 성공했으나 거래 내역 없음. '거래 0'으로 처리합니다.")
                    return SearchResult(
                        product_code=product_code,
                        found=True,
                        product_img_status="거래 0",
                    )

            # Case 2: 검색 결과 목록(result_list)이 존재하지 않는 경우
            else:
                # 이 경우, 검색 결과가 없는 것으로 간주합니다.
                # 추가로 '결과 없음' 요소가 실제로 있는지 확인하여 로직을 더 견고하게 만들 수 있습니다.
                empty_result = await self.page.query_selector(empty_result_selector)
                if empty_result:
                    self.logger.info(f"품번 '{product_code}': 검색 결과가 없습니다. (nodata 요소 확인)")
                else:
                    self.logger.warning(f"품번 '{product_code}': 검색 결과 목록과 '결과 없음' 표시를 모두 찾지 못했습니다.")
                return SearchResult(product_code=product_code, found=False, product_img_status="거래 0")

        except Exception as e:
            error_msg = f"품번 '{product_code}' 검색 중 오류: {e}"
            self.logger.error(error_msg)
            return SearchResult(product_code=product_code, found=False, error=error_msg)


class KreamSearchAutomation:
    """메인 자동화 클래스"""

    def __init__(self, excel_file: str, sheet_name: str):
        self.excel_handler = ExcelHandler(excel_file, sheet_name)
        self.kream_searcher = KreamSearcher()
        self.logger = logging.getLogger(f"{__name__}.KreamSearchAutomation")

    async def run_automation(self) -> None:
        """자동화 프로세스 실행 (수정된 버전)"""
        try:
            self.logger.info("크림 검색 자동화 시작")

            product_codes = self.excel_handler.read_product_codes()
            if not product_codes:
                self.logger.warning("검색할 품번이 없습니다.")
                return

            await self.kream_searcher.initialize_browser()

            # access_kream_site() 호출을 삭제합니다.

            search_results = []
            for i, product_code in enumerate(product_codes, 1):
                self.logger.info(f"진행률: {i}/{len(product_codes)} - {product_code}")
                # 루프 안에서 매번 search_product를 호출합니다.
                result = await self.kream_searcher.search_product(product_code)
                search_results.append(result)
                await asyncio.sleep(1)  # 요청 간 간격 유지

            self.excel_handler.update_search_results(search_results)
            await self.kream_searcher.close_browser()
            self.logger.info("크림 검색 자동화 완료")

        except Exception as e:
            self.logger.error(f"자동화 프로세스 실행 중 오류: {e}")
            if self.kream_searcher.browser:
                await self.kream_searcher.close_browser()
            raise


def setup_logging(log_level: str = "INFO") -> None:
    """로깅 설정"""
    logging.basicConfig(
        level=getattr(logging, log_level.upper()),
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.StreamHandler(),
            logging.FileHandler('kream_search.log', encoding='utf-8')
        ]
    )


async def main(excel_file: str, sheet_name: str) -> None:
    """
    메인 실행 함수
    Args:
        excel_file: 엑셀 파일 경로
        sheet_name: 시트명
    """
    # 로깅 설정
    setup_logging()
    
    logger = logging.getLogger(__name__)
    logger.info("=" * 50)
    logger.info("크림 검색 자동화 프로그램 시작")
    logger.info("=" * 50)
    
    try:
        automation = KreamSearchAutomation(excel_file, sheet_name)
        await automation.run_automation()
        
        logger.info("프로그램 실행 완료")
        
    except Exception as e:
        logger.error(f"프로그램 실행 실패: {e}")
        raise


if __name__ == "__main__":
    import sys
    
    # 명령행 인수 처리
    if len(sys.argv) != 3:
        print("사용법: python kream_search_automation.py <엑셀파일명> <시트명>")
        print("예시: python kream_search_automation.py products.xlsx Sheet1")
        sys.exit(1)
    
    excel_file = sys.argv[1]
    sheet_name = sys.argv[2]
    
    # 비동기 함수 실행
    asyncio.run(main(excel_file, sheet_name))
