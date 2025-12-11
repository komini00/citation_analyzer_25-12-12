"""
논문 출처 추출 및 분석 도구
PDF와 Word 파일에서 출처를 찾고 하이라이트하며 엑셀로 내보내는 기능 제공
"""

import re
from typing import List, Tuple
from dataclasses import dataclass
from pathlib import Path

try:
    import pdfplumber
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False
    print("경고: pdfplumber가 설치되지 않았습니다. PDF 파일을 읽을 수 없습니다.")

try:
    import fitz  # PyMuPDF
    FITZ_AVAILABLE = True
except ImportError:
    FITZ_AVAILABLE = False
    print("경고: PyMuPDF가 설치되지 않았습니다. PDF 하이라이트 기능을 사용할 수 없습니다.")

try:
    from docx import Document
    from docx.enum.text import WD_COLOR_INDEX
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("경고: python-docx가 설치되지 않았습니다. Word 파일을 읽을 수 없습니다.")


@dataclass
class Citation:
    """출처 정보를 담는 데이터 클래스"""
    line_number: int
    citation_text: str
    context_before: str
    context_after: str
    original_line: str  # 원본 줄 텍스트
    start_pos: int  # 출처 시작 위치
    end_pos: int  # 출처 끝 위치
    full_context: str


class CitationExtractor:
    """출처 추출 클래스"""
    
    def __init__(self):
        # 다양한 출처 패턴 정의 (순서 중요: 더 구체적이고 긴 패턴을 먼저)
        self.citation_patterns = [
            # 혼합 출처: 영문과 한국어가 섞인 여러 출처 (가장 포괄적, 먼저 체크)
            # 예: (Lee & Kim, 2024, p. 9; 이희성·권순호, 2020, p. 26)
            # 영문 또는 한국어 출처가 세미콜론으로 구분되어 있음
            # 한국어는 중점(·) 또는 마침표(.)로 구분, "외" 포함 가능
            r'\([A-Z가-힣][a-zA-ZÀ-ÿ가-힣\s&,\.\-·]+(?:et\s+al\.|\s+외)?\s*,\s*\d{4}[a-z]?(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?(?:\s*;\s*[A-Z가-힣][a-zA-ZÀ-ÿ가-힣\s&,\.\-·]+(?:et\s+al\.|\s+외)?\s*,\s*\d{4}[a-z]?(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?)+\)',
            # 한국어 출처: 세미콜론으로 구분된 여러 출처
            # 예: (김윤영·윤혜영, 2018, pp. 147-159; 김윤영·이석환, 2021, p. 123)
            # 예: (경기복지재단, 2015; 김지현·최윤영, 2019, pp. 33-39; 박건도, 2025, p.634)
            # 중점(·) 또는 마침표(.)로 구분, "외" 포함 가능
            r'\([가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*\d{4}(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?(?:\s*;\s*[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*\d{4}(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?)+\)',
            # 영문 출처: 세미콜론으로 구분된 여러 출처 (페이지 정보 포함 가능)
            # 예: (Koncul, 2012; Smith & Puczkó, 2014), (Bockus et al., 2023; Chen et al., 2008; Koh et al., 2010)
            # 예: (Lee & Kim, 2024, p. 9; Smith, 2020, p. 10)
            r'\([A-Z][a-zA-ZÀ-ÿ\s&,\.\-]+(?:et\s+al\.)?\s*,\s*\d{4}[a-z]?(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?(?:\s*[;:]\s*[A-Z][a-zA-ZÀ-ÿ\s&,\.\-]+(?:et\s+al\.)?\s*,\s*\d{4}[a-z]?(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?)+\)',
            # 한국어 출처: 단일 출처 (페이지 정보 포함)
            # 예: (이희성·권순호, 2020, p. 26), (진업·이진민, 2025, p. 372)
            # 예: (이교보 외, 2022, pp. 60-67), (이희연.노승철, 2010, p. 124)
            # 중점(·) 또는 마침표(.)로 구분, "외" 포함 가능
            r'\([가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*\d{4}\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?\)',
            # 한국어 출처: 단일 출처 (페이지 정보 없음)
            # 예: (경기복지재단, 2015), (이교보 외, 2022)
            r'\([가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*\d{4}\)',
            # 영문 출처: 단일 출처 (et al. 포함, 페이지 정보 포함 가능)
            # 예: (Liu et al., 2023), (Zhao et al., 2024, pp. 1-5), (Nieves-Pavón et al., 2023, p. 3)
            r'\([A-Z][a-zA-ZÀ-ÿ\s\-]+et\s+al\.\s*,\s*\d{4}[a-z]?(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?\)',
            # 영문 출처: 단일 출처 (& 포함, 페이지 정보 포함 가능)
            # 예: (Smith & Puczkó, 2014), (Lee & Kim, 2024, p. 9)
            r'\([A-Z][a-zA-ZÀ-ÿ\s\-]+&\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*\d{4}[a-z]?(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?\)',
            # 영문 출처: 단일 출처 (일반, 페이지 정보 포함 가능)
            # 예: (Author, 2020), (Smith, 2020, p. 10), (Author, 2020, pp. 10-15)
            r'\([A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*\d{4}[a-z]?(?:\s*,\s*(?:p|pp)\.\s*\d+(?:-\d+)?)?\)',
            # 괄호 없이 시작하는 여러 출처 (세미콜론/콜론으로 구분)
            # 예: Bočkus et al., 2023; Chen et al., 2008; Koh et al., 2010).
            r'[A-Z][a-zA-ZÀ-ÿ\s&,\.\-]+(?:et\s+al\.)?\s*,\s*\d{4}[a-z]?(?:\s*[;:]\s*[A-Z][a-zA-ZÀ-ÿ\s&,\.\-]+(?:et\s+al\.)?\s*,\s*\d{4}[a-z]?)+\)',
            # [1] 형식
            r'\[\d+\]',
            # (1) 형식은 제외 - 단순 숫자 괄호는 목록 번호이지 출처가 아님
            # 주석 처리: r'\(\d+\)',
            # 표 안 출처: 한글 이름(연도) 형식 (괄호 바로 붙어있음, 공백 없음)
            # 예: 신광식(2023), 권오정(2005), 염두슬(2021)
            # 예: 손해영 외(2011) - "외" 포함
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\(\d{4}[a-z]?\)',
            # 표 안 출처: 한글 이름 (연도) 형식 (괄호 앞에 공백)
            # 예: 안수민김현아 (2021), 이희성·권순호 (2020)
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s+\(\d{4}[a-z]?\)',
            # 표 안 출처: 영문 이름(연도) 형식 (괄호 바로 붙어있음, 공백 없음)
            # 예: Keyes(2002), Gruen et al(2000)
            r'[A-Z][a-zA-ZÀ-ÿ\s&,\.\-]+(?:et\s+al\.?)?\(\d{4}[a-z]?\)',
            # 표 안 출처: 영문 이름 (연도) 형식 (괄호 앞에 공백)
            # 예: Lee & Kim (2024), Smith (2020), Chen et al (2024)
            r'[A-Z][a-zA-ZÀ-ÿ\s&,\.\-]+(?:et\s+al\.?)?\s+\(\d{4}[a-z]?\)',
            # Author (2020) 형식 (괄호 바로 붙어있음, 기존 패턴)
            r'[A-Z][a-zA-Z\s\-]+\(\d{4}[a-z]?\)',
            # Author et al. (2020) 형식 (괄호 바로 붙어있음, 기존 패턴)
            r'[A-Z][a-zA-Z\s\-]+et\s+al\.\s*\(\d{4}[a-z]?\)',
            # [Author, 2020] 형식
            r'\[[A-Z][a-zA-Z\s\-]+,\s*\d{4}[a-z]?\]',
            # Author, 2020 형식 (괄호 없음)
            r'[A-Z][a-zA-Z\s\-]+,\s*\d{4}[a-z]?',
            # 참고문헌 목록 형식: 한국어 저자, "제목", 저널명, 볼륨.이슈 (연도) pp.페이지-페이지
            # 예: 국혜승·김혜연, "지속가능한 제로웨이스트 패션디자인의 특성 연구", 기초조형학연구, 17.1 (2016) pp.32-39. 참조.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*"[^"]+"\s*,\s*[가-힣\s]+,\s*\d+\.\d+\s*\(\d{4}\)\s*(?:pp?\.\s*\d+(?:-\d+)?)?',
            # 참고문헌 목록 형식: 영문 저자, "제목", 저널명, 볼륨 (연도) p.페이지
            # 예: Geissdoerfer, M., Savaget, P., Bocken, N. M. P., & Hultink, E. J. "The circular economy–A new sustainability paradigm?" Journal of Cleaner Production 143 (2017) p.759.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+)*(?:\s*&\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+)?\.\s*"[^"]+"\s+[A-Z][a-zA-Z\s&]+(?:\d+\.\d+)?\s+\d+\s*\(\d{4}\)\s*(?:pp?\.\s*\d+(?:-\d+)?)?',
            # 참고문헌 목록 형식: 영문 저자 (여러 저자, & 포함), "제목", 저널명, 볼륨 (연도) p.페이지 (더 포괄적)
            # 예: Geissdoerfer, M., Savaget, P., Bocken, N. M. P., & Hultink, E. J. "The circular economy–A new sustainability paradigm?" Journal of Cleaner Production 143 (2017) p.759.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:,\s*[A-Z][a-zA-ZÀ-ÿ\s\-\.]+)+(?:\s*&\s*[A-Z][a-zA-ZÀ-ÿ\s\-\.]+)?\.\s*"[^"]+"\s+[A-Z][a-zA-Z\s&]+(?:\d+\.\d+)?\s+\d+\s*\(\d{4}\)\s*(?:pp?\.\s*\d+(?:-\d+)?)?',
            # 참고문헌 목록 형식: 영문 저자, "제목", 저널명, 볼륨.이슈 (연도) pp.페이지-페이지
            # 예: Noorliza, K. "Determinants of an environmentally sustainable model for competitiveness." Sustainability 15.2 (2023) pp.2-4. reference.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z]\.\s*"[^"]+"\s+[A-Z][a-zA-Z\s]+(?:\d+\.\d+)?\s*\(\d{4}\)\s*(?:pp?\.\s*\d+(?:-\d+)?)?',
            # 참고문헌 목록 형식: 한국어 저자, "제목", 학위정보. 연도. 장소. p.페이지 (더 포괄적)
            # 예: 김유진, "지속가능 디자인이 제품 구매태도에 미치는 영향", 국내석사학위논문 이화여자대학교 디자인대학원. 2012. 서울. p.5.
            # 예: • 김유진, "지속가능 디자인이 제품 구매 태도에 미치는 영향", 국내석사학위논문. 이화여자대학교 디자인대학원. 2012. 서울.
            r'[•·]?\s*[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*"[^"]+"\s*,\s*[가-힣\s]+\.\s*\d{4}\.?\s*[가-힣\s]*\.?\s*(?:pp?\.\s*\d+(?:-\d+)?)?',
            # 참고문헌 목록 형식: 한국어 저자, 『제목』, 출판사, 연도, p.페이지
            # 예: 김영찬, 『디자인+철학』, 한양대학교출판부, 2013, p.338.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*[『「][^』」]+[』」]\s*,\s*[가-힣\s]+,\s*\d{4}\s*,\s*(?:pp?\.\s*\d+(?:-\d+)?)?',
            # 참고문헌 목록 형식: • 한국어 저자, 『제목』, 출판사, 연도. (불릿 포인트 포함, 더 포괄적)
            # 예: • 김동하, 『세상을 바꾸는 혁신의 시작, 디자인』, 좋은땅, 2021.
            # 예: • 김수경·여은아, 『섬유·패션산업을 위한 ESG 경영방법론』, 교문사, 2023.
            # 예: • 김영찬, 『디자인+철학』, 한양대학교출판부, 2013.
            r'[•·]?\s*[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*[『「][^』」]+[』」]\s*,\s*[가-힣\s]+,\s*\d{4}\.?',
            # 참고문헌 목록 형식: • 한국어 저자, 『제목』, 연도. (출판사 없음)
            # 예: • 김윤미, 『디자이너 마인드: 핀란드 디자이너 45인의 디자인 철학과 삶을 대하는 자세』, 2020.
            r'[•·]?\s*[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*[『「][^』」]+[』」]\s*,\s*\d{4}\.?',
            # 참고문헌 목록 형식: 한국어 저자, "제목", 박사학위논문 학교명, 연도.
            # 예: 김선욱, "LDA와 BERTopic 기법을 이용한 토픽모델링의 증강과 확장: 국외 문헌정보학분야 학술지 논문을 중심으로", 박사학위논문 경북대학교, 2022.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*"[^"]+"\s*,\s*박사학위논문\s+[가-힣\s]+,\s*\d{4}\.?',
            # 참고문헌 목록 형식: • 한국어 저자, "제목", 석사학위논문 학교명, 연도.
            # 예: • 서기원, "미국디자인특허에 있어서 GUI의 법적 보호에 관한 연구", 석사학위논문 서울대학교 대학원, 2014.
            r'[•·]?\s*[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\s*,\s*"[^"]+"\s*,\s*석사학위논문\s+[가-힣\s]+,\s*\d{4}\.?',
            # 참고문헌 목록 형식: 한국어 여러 저자, "제목", 저널명 (설명) 볼륨 (연도).
            # 예: 남호정, 김진경, 주자희, 최성호, "인간중심의 지능정보사회 실현을 위한 광주대표도서관의 통합공간디자인 USP (Unique Selling Proposition) 전략 도출", 상품문화디자인학연구 (KIPAD 논문집) 65 (2021).
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s*,\s*[가-힣]+(?:\s*[·.]\s*[가-힣]+)*)+\s*,\s*"[^"]+"\s*,\s*[가-힣\s]+(?:\([^)]+\))?\s+\d+\s*\(\d{4}\)\.?',
            # 참고문헌 목록 형식: • 영문 여러 저자, "제목." 저널명 볼륨.이슈 (연도). (더 포괄적)
            # 예: • Jahanian, A., Keshvari, S., Vishwanathan, S. V. N., & Allebach, J. P. "Colors—Messengers of Concepts: Visual Design Mining for Learning Color Semantics." ACM Transactions on Computer-Human Interaction 24.1 (2017).
            # 예: • Johnson Shen, M., Banerjee, S. C., Greene, K., Carpenter, A., & Ostroff, J. S. "A Content Analysis of Unique Selling Propositions of Tobacco Print Ads." American Journal of Health Behavior 41.2 (2017).
            r'[•·]?\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:,\s*[A-Z][a-zA-ZÀ-ÿ\s\-\.]+)+(?:\s*&\s*[A-Z][a-zA-ZÀ-ÿ\s\-\.]+\s*[A-Z]\.)?\.\s*"[^"]+"\.?\s+[A-Z][a-zA-Z\s&]+(?:\d+\.\d+)?\s*\(\d{4}\)\.?',
            # 참고문헌 목록 형식: 웹사이트명. (연도), Accessed 날짜 Retrieve/Retrieved from URL
            # 예: 법률신문. (2025), Accessed Mar-3, 2025 Retrieve from https://www.lawtimes.co.kr/LawFirm-NewsLetter/157295?utm_source=chatgpt.com
            # 예: • 센슈어스 스포티니스. (2025). Accessed Dec-12, 2024. Retrieved from https://www.hyundai.co.kr/tag/1520
            # 예: • 위키백과. (2024). Accessed Oct-11, 2024. Retrieved from https://ko.wikipedia.org/w/index.php?title=%EA%B0%90%EC%A0%95_%EB%B6%84%EC%84%9D&oldid=38183606
            r'[•·]?\s*[가-힣A-Z][가-힣a-zA-Z\s]+\.\s*\(\d{4}\)\.?\s*,?\s*Accessed\s+[^,\.]+(?:,\s*\d{4})?\.?\s+(?:Retrieve|Retrieved)\s+from\s+https?://[^\s]+',
            # APA 스타일: 한국어 저자명. (연도). 논문 제목. 학술지명, 권(호), 쪽수.
            # 예: 김민수. (2024). 인공지능 윤리 교육의 효과 분석. 교육공학연구, 35(1), 12-25.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s*\(\d{4}\)\.\s+[^\.]+\.\s+[가-힣\s]+,\s*\d+\(\d+\),\s*\d+-\d+\.',
            # APA 스타일: 영어 Author, A. A., & Author, B. B. (Year). Title of article. Title of Periodical, Volume(Issue), pages.
            # 예: Smith, J., & Lee, M. (2023). The role of social media in political engagement. Journal of Applied Psychology, 108(4), 512-530.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:,\s*[A-Z][a-zA-ZÀ-ÿ\s\-\.]+)*(?:\s*&\s*[A-Z][a-zA-ZÀ-ÿ\s\-\.]+)?\.\s*\(\d{4}\)\.\s+[^\.]+\.\s+[A-Z][a-zA-Z\s&]+,\s*\d+\(\d+\),\s*\d+-\d+\.',
            # APA 스타일: 영어 (DOI 포함)
            # 예: Miller, S. (2022). Urban density and economic productivity. Nature Cities, 1(1), 1-10. https://doi.org/10.1038/s44243-022-00001-7
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*\(\d{4}\)\.\s+[^\.]+\.\s+[A-Z][a-zA-Z\s&]+,\s*\d+\(\d+\),\s*\d+-\d+\.\s+https?://doi\.org/[^\s]+',
            # APA 스타일: 한국어 단행본 저자명. (연도). 책 제목. 출판사.
            # 예: 박영희. (2023). 현대 사회와 미디어. 한빛출판사.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s*\(\d{4}\)\.\s+[^\.]+\.\s+[가-힣\s]+\.',
            # APA 스타일: 영어 단행본 Author, A. A. (Year). Title of book. Publisher.
            # 예: Johnson, K. (2021). The future of work: A socio-economic perspective. Routledge.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*\(\d{4}\)\.\s+[^\.]+\.\s+[A-Z][a-zA-Z\s&]+\.',
            # APA 스타일: 영어 편집된 책의 챕터 Author, A. A. (Year). Chapter title. In B. B. Editor (Ed.), Title of book (pp. xx-xx). Publisher.
            # 예: Davies, P. (2020). Climate change adaptation. In R. Stern (Ed.), Global environmental challenges (pp. 88-105). Cambridge University Press.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*\(\d{4}\)\.\s+[^\.]+\.\s+In\s+[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:\s*\(Ed\.\))?,\s+[^\(]+\(pp\.\s+\d+-\d+\)\.\s+[A-Z][a-zA-Z\s&]+\.',
            # APA 스타일: 한국어 학위논문 저자명. (연도). 논문 제목 (학위 종류, 수여 대학원).
            # 예: 이지은. (2021). 청년 세대의 주거 불안정 연구 (박사학위논문, 서울대학교 대학원).
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s*\(\d{4}\)\.\s+[^\(]+\([가-힣]+학위논문,\s+[가-힣\s]+\)\.',
            # APA 스타일: 영어 웹사이트 기사 Author, A. A. (Year, Month Day). Title of page. Site Name. URL
            # 예: Bell, E. (2024, February 15). New approaches to quantum computing. Tech Today. https://www.techtoday.com/quantum
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*\(\d{4},\s+[A-Z][a-zA-Z]+\s+\d+\)\.\s+[^\.]+\.\s+[A-Z][a-zA-Z\s&]+\.\s+https?://[^\s]+',
            # MLA 스타일: 영어 편집된 책의 챕터 (edited by 없이)
            # 예: Barthes, Roland. "The Death of the Author." Image Music Text, edited by Stephen Heath, Hill and Wang, 1977, pp. 142-48.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+[A-Z][a-zA-Z\s&]+,\s+edited\s+by\s+[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:\s+[A-Z][a-zA-ZÀ-ÿ\s\-]+)?,\s+[A-Z][a-zA-Z\s&]+,\s+\d{4},\s+pp\.\s+\d+-\d+\.',
            # APA 스타일: 한국어 신문 기사 기자명. (연도, 월 일). 기사 제목. 신문명, 면수.
            # 예: 최현우. (2024, 11월 5일). 한국 경제, 내년 성장률 둔화 전망. 매일경제, A1면.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s*\(\d{4},\s+\d+월\s+\d+일\)\.\s+[^\.]+\.\s+[가-힣\s]+,\s*[A-Z0-9]+면\.',
            # APA 스타일: 영어 보고서 Corporate Author. (Year). Title of report (Report No. XXX). Publisher.
            # 예: World Health Organization. (2023). Global tuberculosis report 2023.
            r'[A-Z][a-zA-Z\s&]+\.\s*\(\d{4}\)\.\s+[^\.]+\.',
            # MLA 스타일: 한국어 저자명. "논문 제목." 학술지명, 권.호 (연도), 쪽수.
            # 예: 오세정. "고전 소설에 나타난 여성상 연구." 국문학연구, 55.3 (2023), 110-135.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s*"[^"]+"\.\s+[가-힣\s]+,\s*\d+\.\d+\s*\(\d{4}\),\s*\d+-\d+\.',
            # MLA 스타일: 영어 Author, First Name. "Title of Article." Title of Journal, vol. number, no. number, Year, pp. page range.
            # 예: Johnson, Emily. "Metaphor and the Posthuman." PMLA, vol. 138, no. 2, 2023, pp. 201-215.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+[A-Z][a-zA-Z\s&]+,\s*vol\.\s*\d+,\s*no\.\s*\d+,\s*\d{4},\s*pp\.\s*\d+-\d+\.',
            # MLA 스타일: 영어 온라인 저널 Author, First Name. "Title of Article." Title of Journal, vol. number, no. number, Year, pp. page range. Database or Website.
            # 예: Lee, Andrew. "Romanticism and the City." The Literary Review, vol. 45, no. 1, 2022, pp. 34-50. JSTOR.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+[A-Z][a-zA-Z\s&]+,\s*vol\.\s*\d+,\s*no\.\s*\d+,\s*\d{4},\s*pp\.\s*\d+-\d+\.\s+[A-Z][a-zA-Z\s&]+\.',
            # MLA 스타일: 한국어 단행본 저자명. 책 제목. 출판사, 출판 연도.
            # 예: 정호승. 한국 현대시의 이해. 문학과지성사, 2024.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s+[^\.]+\.\s+[가-힣\s]+,\s+\d{4}\.',
            # MLA 스타일: 영어 단행본 Author, First Name. Title of Book. Publisher, Year of Publication. (더 포괄적, 여러 단어 이름)
            # 예: Wallace, David Foster. A Supposedly Fun Thing I'll Never Do Again. Little, Brown and Company, 1997.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:\s+[A-Z][a-zA-ZÀ-ÿ\s\-]+)?\.\s+[^\.]+\.\s+[A-Z][a-zA-Z\s&]+,\s+\d{4}\.',
            # MLA 스타일: 영어 편집된 책의 챕터 Author, First Name. "Title of Chapter." Title of Book, edited by Editor First Name Last Name, Publisher, Year, pp. page range.
            # 예: Barthes, Roland. "The Death of the Author." Image Music Text, edited by Stephen Heath, Hill and Wang, 1977, pp. 142-48.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+[A-Z][a-zA-Z\s&]+,\s+edited\s+by\s+[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:\s+[A-Z][a-zA-ZÀ-ÿ\s\-]+)?,\s+[A-Z][a-zA-Z\s&]+,\s+\d{4},\s+pp\.\s+\d+-\d+\.',
            # MLA 스타일: 한국어 웹사이트 기사 저자명 (혹은 기관명). "기사 제목." 웹사이트명, 일/월/연도. URL.
            # 예: 국립국어원. "표준어 규정 개정." 국립국어원 누리집, 10 Mar. 2024. https://www.korean.go.kr/news.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s*"[^"]+"\.\s+[가-힣\s]+,\s+\d+\s+[A-Z][a-z]+\.\s+\d{4}\.\s+https?://[^\s]+',
            # MLA 스타일: 영어 영화 Title of Film. Directed by Director First Name Last Name, Distributor, Year of Release.
            # 예: Parasite. Directed by Bong Joon-ho, CJ Entertainment, 2019.
            r'[A-Z][a-zA-Z\s&]+\.\s+Directed\s+by\s+[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s+[A-Z][a-zA-Z\s&]+,\s+\d{4}\.',
            # MLA 스타일: 영어 TED Talk Presenter, First Name. "Title of Talk." TED, Year, URL.
            # 예: Adichie, Chimamanda Ngozi. "The Danger of a Single Story." TED, 2009, www.ted.com/talks/chimamanda_ngozi_adichie_the_danger_of_a_single_story.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+TED,\s+\d{4},\s+[^\s]+',
            # MLA 스타일: 한국어 개인 서신 발신인 이름. 수신인에게 보낸 서신. 날짜.
            # 예: 김동인. 김유정에게 보낸 서신. 1935년 8월 10일.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s+[가-힣\s]+에게\s+보낸\s+서신\.\s+\d{4}년\s+\d+월\s+\d+일\.',
            # Chicago 스타일: 한국어 저자명. "논문 제목." 학술지명 권, 호 (연도): 쪽수.
            # 예: 김영민. "탈식민주의 담론과 한국 현대 미술." 미술사연구 42 (2023): 55-80.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s*"[^"]+"\.\s+[가-힣\s]+\s+\d+\s*\(?\d{4}\)?:\s*\d+-\d+\.',
            # Chicago 스타일: 영어 Last Name, First Name. "Title of Article." Journal Title Volume, no. Issue (Year): page range.
            # 예: Said, Edward W. "Orientalism Reconsidered." Critical Inquiry 12, no. 1 (1985): 1-17.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+[A-Z][a-zA-Z\s&]+\s+\d+,\s*no\.\s*\d+\s*\(\d{4}\):\s*\d+-\d+\.',
            # Chicago 스타일: 영어 온라인 저널 Last Name, First Name. "Title of Article." Journal Title Volume, no. Issue (Year): page range. URL.
            # 예: Cho, Janice C. "Rethinking the Role of the Humanities." Liberal Arts Today 25, no. 4 (2024): 101-120. https://www.journals.com/la.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+[A-Z][a-zA-Z\s&]+\s+\d+,\s*no\.\s*\d+\s*\(\d{4}\):\s*\d+-\d+\.\s+https?://[^\s]+',
            # Chicago 스타일: 한국어 단행본 저자명. 책 제목. 출판지: 출판사, 출판 연도.
            # 예: 윤재홍. 철학적 사유의 역사. 서울: 아카넷, 2020.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s+[^\.]+\.\s+[가-힣\s]+:\s+[가-힣\s]+,\s+\d{4}\.',
            # Chicago 스타일: 영어 단행본 Last Name, First Name. Title of Book. Place of Publication: Publisher, Year of Publication. (더 포괄적)
            # 예: Foucault, Michel. Discipline and Punish: The Birth of the Prison. New York: Vintage Books, 1995.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+(?:\s+[A-Z][a-zA-ZÀ-ÿ\s\-]+)?\.\s+[^\.]+\.\s+[A-Z][a-zA-Z\s&]+:\s+[A-Z][a-zA-Z\s&]+,\s+\d{4}\.',
            # Chicago 스타일: 영어 편집된 책의 챕터 Last Name, First Name. "Title of Chapter." In Title of Book, edited by Editor First Name Last Name, page range. Place of Publication: Publisher, Year.
            # 예: Geertz, Clifford. "Deep Play: Notes on the Balinese Cockfight." In The Interpretation of Cultures, 412-453. New York: Basic Books, 1973.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+In\s+[A-Z][a-zA-Z\s&]+,\s+\d+-\d+\.\s+[A-Z][a-zA-Z\s&]+:\s+[A-Z][a-zA-Z\s&]+,\s+\d{4}\.',
            # Chicago 스타일: 한국어 웹사이트 저자명/기관명. "페이지 제목." 웹사이트명. 최종 수정일. URL.
            # 예: 한국관광공사. "2024년 관광 트렌드 전망." 한국관광공사. 2024년 1월 1일. [URL]
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?\.\s*"[^"]+"\.\s+[가-힣\s]+\.\s+\d{4}년\s+\d+월\s+\d+일\.\s+https?://[^\s]+',
            # Chicago 스타일: 영어 미출판 박사 논문 Last Name, First Name. "Title of Dissertation." PhD diss., University Name, Year.
            # 예: Chen, Lili. "The Aesthetics of Virtual Reality." PhD diss., University of Chicago, 2023.
            r'[A-Z][a-zA-ZÀ-ÿ\s\-]+,\s*[A-Z][a-zA-ZÀ-ÿ\s\-]+\.\s*"[^"]+"\.\s+PhD\s+diss\.,\s+[A-Z][a-zA-Z\s&]+,\s+\d{4}\.',
            # Chicago 스타일: 영어 정부 문서 Government Name. Agency. Title of Document. Publication Location: Publisher, Year.
            # 예: United States. Department of Health and Human Services. Healthy People 2030. Washington, DC: U.S. Government Printing Office, 2020.
            r'[A-Z][a-zA-Z\s&]+\.\s+[A-Z][a-zA-Z\s&]+\.\s+[^\.]+\.\s+[A-Z][a-zA-Z\s&]+:\s+[A-Z][a-zA-Z\s&]+,\s+\d{4}\.',
            # Chicago 스타일: 한국어 번역서 저자명. 번역서 제목. 역자명 역. 출판지: 출판사, 출판 연도.
            # 예: 홉스봄, 에릭. 극단의 시대: 20세기 역사. 이용우 역. 서울: 까치, 1997.
            r'[가-힣]+(?:\s*[·.]\s*[가-힣]+)*(?:\s+외)?,\s*[가-힣]+\.\s+[^\.]+\.\s+[가-힣]+(?:\s*[·.]\s*[가-힣]+)*\s+역\.\s+[가-힣]+:\s+[가-힣\s]+,\s+\d{4}\.',
        ]
        
        # 통합 패턴 (모든 패턴을 하나로)
        self.combined_pattern = '|'.join([f'({pattern})' for pattern in self.citation_patterns])
    
    def extract_citations_from_text(self, text: str) -> List[Citation]:
        """텍스트에서 출처를 추출"""
        citations = []
        lines = text.split('\n')
        seen_positions = set()  # 중복 제거를 위한 집합
        
        for line_num, line in enumerate(lines, start=1):
            # 각 패턴으로 출처 찾기
            for pattern in self.citation_patterns:
                matches = re.finditer(pattern, line, re.IGNORECASE)
                for match in matches:
                    citation_text = match.group(0)
                    start_pos = match.start()
                    end_pos = match.end()
                    
                    # 중복 제거: 같은 위치의 출처는 한 번만 추가
                    position_key = (line_num, start_pos, end_pos)
                    if position_key in seen_positions:
                        continue
                    seen_positions.add(position_key)
                    
                    # 주변 문맥 추출 (앞뒤 10개 단어, 출처 제외)
                    # 출처를 제외한 텍스트에서 단어 추출
                    before_text = line[:start_pos].strip()
                    after_text = line[end_pos:].strip()
                    
                    # 앞 10개 단어 (출처 이전 텍스트에서)
                    before_words = before_text.split() if before_text else []
                    context_before_words = before_words[-10:] if len(before_words) > 10 else before_words
                    context_before = ' '.join(context_before_words)
                    
                    # 뒤 10개 단어 (출처 이후 텍스트에서)
                    after_words = after_text.split() if after_text else []
                    context_after_words = after_words[:10] if len(after_words) > 10 else after_words
                    context_after = ' '.join(context_after_words)
                    
                    # 전체 문맥 (앞 10개 + 출처 + 뒤 10개)
                    full_context = f"{context_before} {citation_text} {context_after}".strip()
                    
                    citations.append(Citation(
                        line_number=line_num,
                        citation_text=citation_text,
                        context_before=context_before,
                        context_after=context_after,
                        full_context=full_context,
                        original_line=line,  # 원본 줄 텍스트 저장
                        start_pos=start_pos,  # 출처 시작 위치
                        end_pos=end_pos  # 출처 끝 위치
                    ))
        
        # 중복 제거: 더 긴 출처가 짧은 출처를 포함하는 경우 짧은 출처 제거
        citations = self._remove_nested_citations(citations)
        
        return citations
    
    def _remove_nested_citations(self, citations: List[Citation]) -> List[Citation]:
        """중첩된 출처 제거 (긴 출처 안에 포함된 짧은 출처 제거)"""
        if not citations:
            return citations
        
        # 줄 번호별로 그룹화
        citations_by_line = {}
        for citation in citations:
            if citation.line_number not in citations_by_line:
                citations_by_line[citation.line_number] = []
            citations_by_line[citation.line_number].append(citation)
        
        result = []
        for line_num, line_citations in citations_by_line.items():
            # 같은 줄의 출처들을 길이 순으로 정렬 (긴 것부터)
            line_citations.sort(key=lambda x: len(x.citation_text), reverse=True)
            
            for citation in line_citations:
                # 이미 추가된 더 긴 출처에 포함되는지 확인
                is_nested = False
                for existing in result:
                    if (existing.line_number == citation.line_number and 
                        citation.citation_text in existing.citation_text and
                        citation.citation_text != existing.citation_text):
                        is_nested = True
                        break
                
                if not is_nested:
                    result.append(citation)
        
        return result
    
    def read_pdf(self, file_path: str) -> str:
        """PDF 파일 읽기"""
        if not PDF_AVAILABLE:
            raise ImportError("pdfplumber가 설치되지 않았습니다. 'pip install pdfplumber'를 실행하세요.")
        
        text = ""
        try:
            pdf = pdfplumber.open(file_path)
            try:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + "\n"
            finally:
                pdf.close()
        except Exception as e:
            raise Exception(f"PDF 파일 읽기 오류: {str(e)}")
        
        return text
    
    def read_docx(self, file_path: str) -> str:
        """Word 파일 읽기 (단락 + 표 + 각주 포함)"""
        if not DOCX_AVAILABLE:
            raise ImportError("python-docx가 설치되지 않았습니다. 'pip install python-docx'를 실행하세요.")
        
        text = ""
        try:
            doc = Document(file_path)
            # 단락 읽기
            for paragraph in doc.paragraphs:
                text += paragraph.text + "\n"
            
            # 표 읽기
            for table in doc.tables:
                for row in table.rows:
                    row_text = []
                    for cell in row.cells:
                        cell_text = cell.text.strip()
                        if cell_text:
                            row_text.append(cell_text)
                    if row_text:
                        text += " ".join(row_text) + "\n"
            
            # 각주 읽기
            try:
                if hasattr(doc.part, 'footnotes_part') and doc.part.footnotes_part is not None:
                    footnotes_xml = doc.part.footnotes_part._blob
                    # XML에서 각주 텍스트 추출
                    from xml.etree import ElementTree as ET
                    try:
                        root = ET.fromstring(footnotes_xml)
                        # w:footnote 요소 찾기
                        namespace = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
                        for footnote in root.findall('.//w:footnote', namespace):
                            # 각주 ID가 0이 아니면 (0은 구분자)
                            footnote_id = footnote.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id')
                            if footnote_id and footnote_id != '0':
                                # 각주 내의 모든 텍스트 추출
                                footnote_texts = []
                                for t in footnote.findall('.//w:t', namespace):
                                    if t.text:
                                        footnote_texts.append(t.text)
                                if footnote_texts:
                                    footnote_text = ' '.join(footnote_texts)
                                    text += footnote_text + "\n"
                    except Exception as e:
                        # XML 파싱 실패 시 무시하고 계속 진행
                        pass
            except Exception as e:
                # 각주 읽기 실패 시 무시하고 계속 진행
                pass
        except Exception as e:
            raise Exception(f"Word 파일 읽기 오류: {str(e)}")
        
        return text
    
    def highlight_citations_in_docx(self, file_path: str, output_path: str) -> bool:
        """Word 파일에서 출처를 하이라이트"""
        if not DOCX_AVAILABLE:
            raise ImportError("python-docx가 설치되지 않았습니다.")
        
        try:
            doc = Document(file_path)
            text = self.read_docx(file_path)
            citations = self.extract_citations_from_text(text)
            
            # 출처 텍스트 집합 생성
            citation_texts = {citation.citation_text for citation in citations}
            
            # 각 단락에서 출처 찾아서 하이라이트
            for paragraph in doc.paragraphs:
                if not paragraph.text:
                    continue
                
                paragraph_text = paragraph.text
                
                # 단락에서 모든 출처 위치 찾기
                found_positions = []
                for citation_text in citation_texts:
                    start = 0
                    while True:
                        idx = paragraph_text.find(citation_text, start)
                        if idx == -1:
                            break
                        found_positions.append((idx, idx + len(citation_text), citation_text))
                        start = idx + 1
                
                # 출처가 없으면 다음 단락으로
                if not found_positions:
                    continue
                
                # 위치를 정렬하고 중복 제거
                found_positions.sort(key=lambda x: x[0])
                non_overlapping = []
                for start, end, text in found_positions:
                    if not non_overlapping or start >= non_overlapping[-1][1]:
                        non_overlapping.append((start, end, text))
                
                # 단락을 다시 작성
                paragraph.clear()
                last_pos = 0
                
                for start, end, citation_text in non_overlapping:
                    # 출처 이전 텍스트
                    if start > last_pos:
                        before_text = paragraph_text[last_pos:start]
                        if before_text:
                            paragraph.add_run(before_text)
                    
                    # 출처 하이라이트
                    citation_run = paragraph.add_run(citation_text)
                    citation_run.font.highlight_color = WD_COLOR_INDEX.YELLOW
                    citation_run.font.bold = True
                    
                    last_pos = end
                
                # 남은 텍스트 추가
                if last_pos < len(paragraph_text):
                    remaining_text = paragraph_text[last_pos:]
                    if remaining_text:
                        paragraph.add_run(remaining_text)
            
            # 표에서 출처 찾아서 하이라이트
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        # 셀의 각 단락에서 출처 찾기
                        for paragraph in cell.paragraphs:
                            if not paragraph.text:
                                continue
                            
                            paragraph_text = paragraph.text
                            
                            # 단락에서 모든 출처 위치 찾기
                            found_positions = []
                            for citation_text in citation_texts:
                                start = 0
                                while True:
                                    idx = paragraph_text.find(citation_text, start)
                                    if idx == -1:
                                        break
                                    found_positions.append((idx, idx + len(citation_text), citation_text))
                                    start = idx + 1
                            
                            # 출처가 없으면 다음 단락으로
                            if not found_positions:
                                continue
                            
                            # 위치를 정렬하고 중복 제거
                            found_positions.sort(key=lambda x: x[0])
                            non_overlapping = []
                            for start, end, text in found_positions:
                                if not non_overlapping or start >= non_overlapping[-1][1]:
                                    non_overlapping.append((start, end, text))
                            
                            # 단락을 다시 작성
                            paragraph.clear()
                            last_pos = 0
                            
                            for start, end, citation_text in non_overlapping:
                                # 출처 이전 텍스트
                                if start > last_pos:
                                    before_text = paragraph_text[last_pos:start]
                                    if before_text:
                                        paragraph.add_run(before_text)
                                
                                # 출처 하이라이트
                                citation_run = paragraph.add_run(citation_text)
                                citation_run.font.highlight_color = WD_COLOR_INDEX.YELLOW
                                citation_run.font.bold = True
                                
                                last_pos = end
                            
                            # 남은 텍스트 추가
                            if last_pos < len(paragraph_text):
                                remaining_text = paragraph_text[last_pos:]
                                if remaining_text:
                                    paragraph.add_run(remaining_text)
            
            # 각주에서 출처 찾아서 하이라이트
            try:
                if hasattr(doc.part, 'footnotes_part') and doc.part.footnotes_part is not None:
                    from xml.etree import ElementTree as ET
                    footnotes_xml = doc.part.footnotes_part._blob
                    try:
                        root = ET.fromstring(footnotes_xml)
                        namespace = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
                        
                        for footnote in root.findall('.//w:footnote', namespace):
                            footnote_id = footnote.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id')
                            if footnote_id and footnote_id != '0':
                                # 각주 내의 모든 텍스트 추출
                                footnote_texts = []
                                for t in footnote.findall('.//w:t', namespace):
                                    if t.text:
                                        footnote_texts.append(t.text)
                                
                                if footnote_texts:
                                    footnote_text = ' '.join(footnote_texts)
                                    
                                    # 각주에서 출처 찾기
                                    for citation_text in citation_texts:
                                        if citation_text in footnote_text:
                                            # 각주 내의 텍스트 run에 하이라이트 적용
                                            for t in footnote.findall('.//w:t', namespace):
                                                if citation_text in (t.text or ''):
                                                    # 하이라이트 속성 추가
                                                    rPr = t.getparent().find('w:rPr', namespace)
                                                    if rPr is None:
                                                        rPr = OxmlElement('w:rPr')
                                                        t.getparent().insert(0, rPr)
                                                    
                                                    highlight = OxmlElement('w:highlight')
                                                    highlight.set(qn('w:val'), 'yellow')
                                                    rPr.append(highlight)
                    except Exception as e:
                        # XML 파싱 실패 시 무시하고 계속 진행
                        pass
            except Exception as e:
                # 각주 하이라이트 실패 시 무시하고 계속 진행
                pass
            
            doc.save(output_path)
            return True
        except Exception as e:
            raise Exception(f"하이라이트 적용 오류: {str(e)}")
    
    def highlight_citations_in_pdf(self, file_path: str, output_path: str) -> bool:
        """PDF 파일에서 출처를 하이라이트"""
        if not FITZ_AVAILABLE:
            raise ImportError("PyMuPDF가 설치되지 않았습니다. 'pip install pymupdf'를 실행하세요.")
        
        try:
            # PDF 파일 읽기 및 출처 추출
            text = self.read_pdf(file_path)
            citations = self.extract_citations_from_text(text)
            
            if not citations:
                print("하이라이트할 출처가 없습니다.")
                return False
            
            # 출처 텍스트 집합 생성
            citation_texts = {citation.citation_text for citation in citations}
            
            # PDF 문서 열기
            doc = fitz.open(file_path)
            
            # 각 페이지에서 출처 찾아서 하이라이트
            highlighted_count = 0
            highlighted_positions = set()  # 이미 하이라이트된 위치 추적 (중복 방지)
            
            for page_num, page in enumerate(doc):
                # 페이지의 텍스트 블록 정보 가져오기 (정확한 위치 정보 포함)
                text_dict = page.get_text("dict")
                
                # 각 출처 텍스트를 페이지에서 찾기
                for citation_text in citation_texts:
                    for block in text_dict.get("blocks", []):
                        if "lines" not in block:
                            continue
                        
                        for line in block["lines"]:
                            if "spans" not in line:
                                continue
                            
                            # 라인 텍스트 조합
                            line_text = ""
                            for span in line["spans"]:
                                line_text += span.get("text", "")
                            
                            # 출처 텍스트가 이 라인에 있는지 확인
                            start_idx = line_text.find(citation_text)
                            if start_idx != -1:
                                # 이미 하이라이트된 위치인지 확인
                                position_key = (page_num, start_idx, start_idx + len(citation_text))
                                if position_key in highlighted_positions:
                                    continue
                                
                                # 출처 텍스트의 정확한 위치 계산
                                char_pos = 0
                                citation_rects = []
                                
                                for span in line["spans"]:
                                    span_text = span.get("text", "")
                                    span_start = char_pos
                                    span_end = char_pos + len(span_text)
                                    citation_end_idx = start_idx + len(citation_text)
                                    
                                    # 출처가 이 span에 포함되어 있는지 확인
                                    if span_start < citation_end_idx and span_end > start_idx:
                                        span_bbox = fitz.Rect(span["bbox"])
                                        citation_rects.append(span_bbox)
                                    
                                    char_pos = span_end
                                
                                # 정확한 하이라이트 영역 생성
                                if citation_rects:
                                    # 모든 span의 영역을 합쳐서 하나의 사각형으로 만들기
                                    min_x = min(rect.x0 for rect in citation_rects)
                                    min_y = min(rect.y0 for rect in citation_rects)
                                    max_x = max(rect.x1 for rect in citation_rects)
                                    max_y = max(rect.y1 for rect in citation_rects)
                                    
                                    highlight_rect = fitz.Rect(min_x, min_y, max_x, max_y)
                                    
                                    # 하이라이트 주석 추가
                                    highlight = page.add_highlight_annot(highlight_rect)
                                    # 하이라이트 색상 설정 (노란색)
                                    highlight.set_colors(stroke=[1, 1, 0])  # RGB: 노란색
                                    highlight.update()
                                    highlighted_count += 1
                                    highlighted_positions.add(position_key)
                                    break  # 이 라인에서 찾았으므로 다음 출처로
            
            # 변경 사항 저장
            doc.save(output_path)
            doc.close()
            
            # 파일 핸들이 완전히 해제되도록 약간 대기
            import time
            time.sleep(0.1)
            
            print(f"총 {highlighted_count}개의 출처에 하이라이트를 적용했습니다.")
            return True
        except Exception as e:
            raise Exception(f"PDF 하이라이트 적용 오류: {str(e)}")
    
    def process_file(self, file_path: str) -> Tuple[str, List[Citation]]:
        """파일을 읽고 출처를 추출"""
        file_path = Path(file_path)
        
        if not file_path.exists():
            raise FileNotFoundError(f"파일을 찾을 수 없습니다: {file_path}")
        
        # 파일 확장자에 따라 읽기 방법 선택
        ext = file_path.suffix.lower()
        
        if ext == '.pdf':
            text = self.read_pdf(str(file_path))
        elif ext in ['.docx', '.doc']:
            text = self.read_docx(str(file_path))
        else:
            raise ValueError(f"지원하지 않는 파일 형식입니다: {ext}")
        
        # 출처 추출
        citations = self.extract_citations_from_text(text)
        
        return text, citations

