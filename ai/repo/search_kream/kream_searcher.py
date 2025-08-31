"""
크림 사이트 검색 모듈
"""

from itertools import product
import logging
from typing import Optional
from playwright.async_api import async_playwright, Page, Browser
from utils import SearchResult


class KreamSearcher:
    """크림 사이트 검색을 담당하는 클래스"""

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
                    
                    # product_id 추출
                    product_id = await self._extract_product_id(result_list)
                    
                    # 관심과 리뷰 정보 추출
                    interest_count, review_count = await self._extract_interest_review_info(result_list)
                    
                    return SearchResult(
                        product_code=product_code,
                        found=True,
                        trade_volume=status_value,
                        interest_count=interest_count,
                        review_count=review_count,
                        product_id=product_id
                    )
                else:
                    self.logger.info(f"품번 '{product_code}': 검색 성공했으나 거래 내역 없음. '거래 0'으로 처리합니다.")
                    
                    # product_id 추출
                    product_id = await self._extract_product_id(result_list)
                    
                    # 관심과 리뷰 정보 추출
                    interest_count, review_count = await self._extract_interest_review_info(result_list)
                    
                    return SearchResult(
                        product_code=product_code,
                        found=True,
                        trade_volume="거래 0",
                        interest_count=interest_count,
                        review_count=review_count,
                        product_id=product_id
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
                return SearchResult(product_code=product_code, found=False, trade_volume="거래 0")

        except Exception as e:
            error_msg = f"품번 '{product_code}' 검색 중 오류: {e}"
            self.logger.error(error_msg)
            return SearchResult(product_code=product_code, found=False, error=error_msg)

    async def _extract_product_id(self, result_list) -> str:
        """
        검색 결과에서 data-product-id 값을 추출하는 함수
        Args:
            result_list: 검색 결과 목록 요소
        Returns:
            str: product_id 값
        """
        try:
            # data-product-id 속성 추출
            # product_id = await result_list.get_attribute('div.data-product-id')
            product_id = await result_list.query_selector('div[data-product-id]')
            if product_id:
                # self.logger.info(f"product_id 추출: {product_id}")
                return await product_id.get_attribute("data-product-id")
            else:
                self.logger.warning("data-product-id 속성을 찾을 수 없습니다.")
                return ""
        except Exception as e:
            self.logger.error(f"product_id 추출 중 오류: {e}")
            return ""

    async def _extract_interest_review_info(self, result_list) -> tuple[str, str]:
        """
        검색 결과에서 관심과 리뷰 정보를 추출하는 함수
        Args:
            result_list: 검색 결과 목록 요소
        Returns:
            tuple[str, str]: (관심 수, 리뷰 수)
        """
        try:
            # action_wish_review div 찾기
            action_wish_review = await result_list.query_selector('div.action_wish_review')
            
            if not action_wish_review:
                self.logger.info("action_wish_review div를 찾을 수 없습니다. 관심과 리뷰를 0으로 설정합니다.")
                return "0", "0"
            
            # 관심 수 추출
            wish_figure = await action_wish_review.query_selector('span.wish_figure')
            interest_count = "0"
            if wish_figure:
                interest_count = await wish_figure.inner_text()
                self.logger.info(f"관심 수 추출: {interest_count}")
            else:
                self.logger.info("wish_figure span을 찾을 수 없습니다. 관심을 0으로 설정합니다.")
            
            # 리뷰 수 추출 (2번째 span에서 가져오기)
            review_figure = await action_wish_review.query_selector('span.review_figure')
            review_count = "0"
            if review_figure:
                # span.review_figure 하위의 모든 span 찾기
                review_spans = await review_figure.query_selector_all('span')
                if len(review_spans) >= 2:
                    # 2번째 span의 값 가져오기
                    review_count = await review_spans[1].inner_text()
                    self.logger.info(f"리뷰 수 추출 (2번째 span): {review_count}")
                else:
                    # span이 2개 미만이면 첫 번째 span 사용
                    review_count = await review_figure.inner_text()
                    self.logger.info(f"리뷰 수 추출 (첫 번째 span): {review_count}")
            else:
                self.logger.info("review_figure span을 찾을 수 없습니다. 리뷰를 0으로 설정합니다.")
            
            return interest_count, review_count
            
        except Exception as e:
            self.logger.error(f"관심과 리뷰 정보 추출 중 오류: {e}")
            return "0", "0"
