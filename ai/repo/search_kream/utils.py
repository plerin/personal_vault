"""
공통 유틸리티 모듈
"""

import logging
from dataclasses import dataclass
from typing import Optional


@dataclass
class SearchResult:
    """검색 결과를 담는 데이터 클래스"""
    product_code: str
    found: bool
    trade_volume: Optional[str] = None
    interest_count: Optional[str] = None
    review_count: Optional[str] = None
    product_id: Optional[str] = None
    error: Optional[str] = None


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


def extract_trade_number(trade_volume: str) -> str:
    """
    거래량 문자열에서 숫자만 추출하는 함수
    Args:
        trade_volume: 거래량 문자열 (예: "거래 5", "거래 0", "거래 12")
    Returns:
        str: 추출된 숫자 (예: "5", "0", "12")
    """
    if not trade_volume:
        return "0"
    
    # "거래 " 접두사 제거
    if trade_volume.startswith("거래 "):
        number_part = trade_volume.replace("거래 ", "")
    else:
        number_part = trade_volume
    
    # 숫자만 추출
    import re
    numbers = re.findall(r'\d+', number_part)
    
    if numbers:
        return numbers[0]
    else:
        return "0"


def extract_interest_review_number(value: str) -> str:
    """
    관심/리뷰 문자열에서 숫자만 추출하는 함수
    Args:
        value: 관심/리뷰 문자열 (예: "관심 5", "리뷰 3", "관심 12")
    Returns:
        str: 추출된 숫자 (예: "5", "3", "12")
    """
    if not value:
        return "0"
    
    # "관심 " 또는 "리뷰 " 접두사 제거
    if value.startswith("관심 "):
        number_part = value.replace("관심 ", "").strip()
    elif value.startswith("리뷰 "):
        number_part = value.replace("리뷰 ", "").strip()
    else:
        number_part = value.strip()
    
    # # 숫자만 추출
    # import re
    # numbers = re.findall(r'\d+', number_part)
    
    # if numbers:
    #     return numbers[0]
    # else:
    #     return "0"

    try:
        # 2. '만' 단위 처리 ('1만', '2.5만' 등)
        if '만' in number_part:
            # '만' 단위를 제거하고 float으로 변환한 뒤 10000을 곱합니다.
            # '2.5만'과 같은 소수점 케이스를 위해 float() 사용 후 int()로 변환합니다.
            num = float(number_part.replace('만', ''))
            return int(num * 10000)
        
        # 3. '만' 단위가 없는 경우, 쉼표(,)를 제거하고 숫자로 변환
        else:
            return int(number_part.replace(',', ''))
            
    except (ValueError, TypeError):
        # 숫자로 변환할 수 없는 예외적인 문자열이 들어올 경우 0을 반환
        return 0
