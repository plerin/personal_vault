"""
엑셀 파일 처리 모듈
"""

import logging
from pathlib import Path
from typing import Optional, List, Tuple
import openpyxl
from utils import SearchResult, extract_trade_number, extract_interest_review_number


class ExcelColumnManager:
    """엑셀 열 관리를 담당하는 클래스"""

    def __init__(self, file_path: str, sheet_name: str):
        self.file_path = Path(file_path)
        self.sheet_name = sheet_name
        self.logger = logging.getLogger(f"{__name__}.ExcelColumnManager")

    def find_column_by_name(self, column_name: str) -> Optional[int]:
        """
        열 이름으로 열 번호를 찾는 함수
        Args:
            column_name: 찾을 열 이름
        Returns:
            Optional[int]: 열 번호 (1부터 시작), 없으면 None
        """
        try:
            workbook = openpyxl.load_workbook(self.file_path)
            worksheet = workbook[self.sheet_name]
            
            header_row = 1
            for col in range(1, worksheet.max_column + 1):
                if worksheet.cell(header_row, col).value == column_name:
                    return col
            return None
        except Exception as e:
            self.logger.error(f"열 '{column_name}' 검색 실패: {e}")
            return None

    def check_column_exist(self, column_name: str) -> bool:
        """
        열이 존재하는지 확인하는 함수
        Args:
            column_name: 확인할 열 이름
        Returns:
            bool: 열 존재 여부
        """
        
        is_column_exist = True if self.find_column_by_name(column_name) else False    
        
        return is_column_exist

    def add_result_columns(self, source_column_name: str) -> Tuple[int, int, int, int, int]:
        """
        결과 열들을 추가하는 함수 (새 열을 삽입하여 추가)
        Args:
            source_column_name: 소스 열 이름
        Returns:
            Tuple[int, int, int, int, int]: (소스열, 판매여부열, 거래량열, 관심열, 리뷰열) 번호
        """
        try:
            workbook = openpyxl.load_workbook(self.file_path)
            worksheet = workbook[self.sheet_name]
            
            # 소스 열 찾기
            source_col = self.find_column_by_name(source_column_name)
            if source_col is None:
                raise ValueError(f"소스 열 '{source_column_name}'을 찾을 수 없습니다.")

            # 기존 결과 열들이 있는지 확인
            sales_status_exists = self.check_column_exist("판매여부(Y/N)")
            trade_volume_exists = self.check_column_exist("거래량")
            interest_exists = self.check_column_exist("관심")
            review_exists = self.check_column_exist("리뷰")
            
            if sales_status_exists and trade_volume_exists and interest_exists and review_exists:
                self.logger.info("모든 결과 열이 이미 존재합니다. 열 추가를 스킵합니다.")
                return source_col, source_col+1, source_col+2, source_col+3, source_col+4

            # 새 열 추가 (4개 열)
            worksheet.insert_cols(source_col + 1, 4)
            header_row = 1
            
            # 판매여부 열 이름 설정
            sales_status_col = source_col + 1
            worksheet.cell(header_row, sales_status_col).value = "판매여부(Y/N)"
            self.logger.info(f"판매여부(Y/N) 열 '{sales_status_col}'번 삽입됨")
            
            # 거래량 열 이름 설정
            trade_volume_col = source_col + 2
            worksheet.cell(header_row, trade_volume_col).value = "거래량"
            self.logger.info(f"거래량 열 '{trade_volume_col}'번 삽입됨")
            
            # 관심 열 이름 설정
            interest_col = source_col + 3
            worksheet.cell(header_row, interest_col).value = "관심"
            self.logger.info(f"관심 열 '{interest_col}'번 삽입됨")
            
            # 리뷰 열 이름 설정
            review_col = source_col + 4
            worksheet.cell(header_row, review_col).value = "리뷰"
            self.logger.info(f"리뷰 열 '{review_col}'번 삽입됨")
            
            # 파일 저장
            workbook.save(self.file_path)
            
            return source_col, sales_status_col, trade_volume_col, interest_col, review_col
            
        except Exception as e:
            self.logger.error(f"결과 열 추가 실패: {e}")
            raise


class ExcelDataHandler:
    """엑셀 데이터 처리를 담당하는 클래스"""

    def __init__(self, file_path: str, sheet_name: str):
        self.file_path = Path(file_path)
        self.sheet_name = sheet_name
        self.logger = logging.getLogger(f"{__name__}.ExcelDataHandler")

    def read_product_codes_with_status(self, column_name: str, sales_status_col: int) -> List[Tuple[str, int]]:
        """
        시트에서 지정된 열의 품번 데이터를 읽어오는 함수 (이미 검색된 상품 제외)
        Args:
            column_name: 읽을 열 이름
            sales_status_col: 판매여부 열 번호
        Returns:
            List[Tuple[str, int]]: (품번, 행번호) 리스트
        """
        try:
            self.logger.info(f"열 '{column_name}'에서 미검색 품번 데이터 읽기 시작")

            workbook = openpyxl.load_workbook(self.file_path)
            worksheet = workbook[self.sheet_name]

            # 지정된 열 찾기
            header_row = 1
            product_code_col = None
            for col in range(1, worksheet.max_column + 1):
                if worksheet.cell(header_row, col).value == column_name:
                    product_code_col = col
                    break
            
            if product_code_col is None:
                raise ValueError(f"'{column_name}' 열을 찾을 수 없습니다.")

            # 데이터 추출 (헤더 제외, 이미 검색된 상품 제외)
            product_codes_with_rows = []
            for row in range(header_row + 1, worksheet.max_row + 1):
                cell_value = worksheet.cell(row, product_code_col).value
                if cell_value:
                    # 판매여부 열에 이미 값이 있는지 확인
                    sales_status = worksheet.cell(row, sales_status_col).value
                    if sales_status is None or str(sales_status).strip() == "":
                        # 아직 검색되지 않은 상품만 추가
                        product_codes_with_rows.append((str(cell_value).strip(), row))

            self.logger.info(f"총 {len(product_codes_with_rows)}개의 미검색 품번을 읽었습니다.")
            return product_codes_with_rows

        except Exception as e:
            self.logger.error(f"품번 데이터 읽기 실패: {e}")
            raise

    def update_single_search_result(self, result: SearchResult, row_number: int,
                                  source_col: int, sales_status_col: int, trade_volume_col: int, 
                                  interest_col: int, review_col: int) -> None:
        """
        단일 검색 결과를 시트에 즉시 업데이트하는 함수
        Args:
            result: 검색 결과
            row_number: 업데이트할 행 번호
            source_col: 소스 열 번호 (하이퍼링크 추가용)
            sales_status_col: 판매여부 열 번호
            trade_volume_col: 거래량 열 번호
            interest_col: 관심 열 번호
            review_col: 리뷰 열 번호
        """
        try:
            workbook = openpyxl.load_workbook(self.file_path)
            worksheet = workbook[self.sheet_name]

            # 소스 열에 하이퍼링크 추가
            if result.found:
                # product_id가 있으면 사용, 없으면 product_code 사용
                link_id = result.product_id if result.product_id else result.product_code
                product_url = f"https://kream.co.kr/products/{link_id}"
                cell = worksheet.cell(row_number, source_col)
                cell.hyperlink = product_url
                cell.value = result.product_code
                self.logger.info(f"하이퍼링크 추가: {result.product_code} -> {product_url} (ID: {link_id})")

            # 판매여부 업데이트
            sales_status = "Y" if result.found else "N"
            worksheet.cell(row_number, sales_status_col).value = sales_status
            
            # 거래량 업데이트 (숫자만 추출)
            trade_volume = result.trade_volume or "거래 0"
            trade_number = extract_trade_number(trade_volume)
            worksheet.cell(row_number, trade_volume_col).value = trade_number
            
            # 관심 수 업데이트 (숫자만 추출)
            interest_count = result.interest_count or "0"
            interest_number = extract_interest_review_number(interest_count)
            worksheet.cell(row_number, interest_col).value = interest_number
            
            # 리뷰 수 업데이트 (숫자만 추출)
            review_count = result.review_count or "0"
            review_number = extract_interest_review_number(review_count)
            worksheet.cell(row_number, review_col).value = review_number
            
            # 파일 즉시 저장
            workbook.save(self.file_path)
            
            self.logger.info(f"품번 {result.product_code} (행 {row_number}): 판매여부={sales_status}, 거래량={trade_number}, 관심={interest_number}, 리뷰={review_number} - 즉시 저장됨")

        except Exception as e:
            self.logger.error(f"단일 검색 결과 업데이트 실패: {e}")
            raise
