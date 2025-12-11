"""
엑셀 내보내기 기능
출처 정보를 엑셀 파일로 저장
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from typing import List
from citation_extractor import Citation


class ExcelExporter:
    """엑셀 내보내기 클래스"""
    
    def __init__(self):
        self.header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        self.header_font = Font(bold=True, color="FFFFFF", size=11)
        self.cell_font = Font(size=10)
        self.cell_alignment = Alignment(wrap_text=True, vertical="top")
    
    def export_citations(self, citations: List[Citation], output_path: str):
        """출처 정보를 엑셀 파일로 내보내기"""
        if not citations:
            print("출처가 없어서 엑셀 파일을 생성할 수 없습니다.")
            return
        
        # 데이터 준비
        data = []
        for citation in citations:
            # 앞 10개 단어 + 출처 + 뒤 10개 단어만 표시 (본문 전체가 아닌 단어만)
            # context_before와 context_after에서 출처가 포함되어 있을 수 있으므로 제거
            context_before = citation.context_before
            context_after = citation.context_after
            citation_text = citation.citation_text
            
            # context_before에서 출처 텍스트 제거 (중복 방지)
            if citation_text in context_before:
                # 출처가 포함된 경우, 출처 이전 부분만 사용
                idx = context_before.find(citation_text)
                if idx != -1:
                    context_before = context_before[:idx].strip()
            
            # context_after에서 출처 텍스트 제거 (중복 방지)
            if citation_text in context_after:
                # 출처가 포함된 경우, 출처 이후 부분만 사용
                idx = context_after.find(citation_text)
                if idx != -1:
                    context_after = context_after[idx + len(citation_text):].strip()
            
            # 앞 10개 단어 + 출처 + 뒤 10개 단어 조합
            full_context = f"{context_before} {citation_text} {context_after}".strip()
            
            data.append({
                '줄 번호': citation.line_number,
                '출처': citation.citation_text,
                '문맥 (앞 10개 단어 + 출처 + 뒤 10개 단어)': full_context,
            })
        
        # DataFrame 생성
        df = pd.DataFrame(data)
        
        # 엑셀 파일로 저장
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='출처 목록')
            
            # 워크시트 가져오기
            worksheet = writer.sheets['출처 목록']
            
            # 헤더 스타일 적용
            for cell in worksheet[1]:
                cell.fill = self.header_fill
                cell.font = self.header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            
            # 열 너비 자동 조정
            column_widths = {
                'A': 12,  # 줄 번호
                'B': 40,  # 출처
                'C': 100,  # 문맥 (앞 10개 단어 + 출처 + 뒤 10개 단어)
            }
            
            for col, width in column_widths.items():
                worksheet.column_dimensions[col].width = width
            
            # 데이터 셀 스타일 적용
            for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row):
                for cell in row:
                    cell.font = self.cell_font
                    cell.alignment = self.cell_alignment
        
        print(f"엑셀 파일이 저장되었습니다: {output_path}")

