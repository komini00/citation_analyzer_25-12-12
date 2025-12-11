"""
논문 출처 분석 웹 앱
Streamlit을 사용한 직관적인 GUI
"""

import streamlit as st
import os
import tempfile
import time
from pathlib import Path
from citation_extractor import CitationExtractor
from excel_exporter import ExcelExporter

def safe_delete_file(file_path, max_retries=3):
    """파일을 안전하게 삭제하는 함수"""
    if not file_path or not os.path.exists(file_path):
        return
    
    for attempt in range(max_retries):
        try:
            # 파일이 사용 중일 수 있으므로 잠시 대기
            if attempt > 0:
                time.sleep(0.5)
            os.unlink(file_path)
            return
        except (PermissionError, OSError) as e:
            if attempt == max_retries - 1:
                # 마지막 시도에서도 실패하면 무시 (임시 파일이므로)
                pass
            else:
                continue

# 페이지 설정
st.set_page_config(
    page_title="논문 출처 분석 도구",
    page_icon="📚",
    layout="wide",
    initial_sidebar_state="expanded"
)

# 제목 및 설명
st.title("📚 논문 출처 분석 도구")
st.markdown("---")
st.markdown("""
### 📋 기능
- **Word 파일**에서 출처 자동 탐지
- **엑셀 파일**로 출처 목록 내보내기
- **하이라이트된 파일** 자동 생성

### 🚀 사용 방법
1. 아래에 Word 파일을 업로드하세요
2. 자동으로 분석이 시작됩니다
3. 결과 파일을 다운로드하세요
""")

# 사이드바
with st.sidebar:
    st.header("ℹ️ 정보")
    st.markdown("""
    ### 지원 형식
    - **Word 파일** (.docx, .doc)
    """)
    
    st.markdown("---")
    st.markdown("### 📊 결과 파일")
    st.markdown("""
    1. **엑셀 파일**: 출처 목록과 문맥 정보
    2. **하이라이트 파일**: 출처가 표시된 원본 파일
    """)

# 파일 업로드
uploaded_file = st.file_uploader(
    "📄 논문 파일을 업로드하세요",
    type=['docx', 'doc'],
    help="Word 파일을 선택하세요"
)

if uploaded_file is not None:
    # 파일 정보 표시
    file_ext = Path(uploaded_file.name).suffix.lower()
    st.success(f"✅ 파일 업로드 완료: **{uploaded_file.name}**")
    
    # 진행 상황 표시
    progress_bar = st.progress(0)
    status_text = st.empty()
    
    try:
        # 임시 파일로 저장
        with tempfile.NamedTemporaryFile(delete=False, suffix=file_ext) as tmp_file:
            tmp_file.write(uploaded_file.getvalue())
            tmp_file_path = tmp_file.name
        
        # 출처 추출기 초기화
        status_text.text("🔄 파일을 읽고 출처를 찾는 중...")
        progress_bar.progress(20)
        
        extractor = CitationExtractor()
        text, citations = extractor.process_file(tmp_file_path)
        
        if not citations:
            st.warning("⚠️ 출처를 찾을 수 없습니다. 파일에 출처가 있는지 확인해주세요.")
            os.unlink(tmp_file_path)
        else:
            status_text.text(f"✅ {len(citations)}개의 출처를 찾았습니다!")
            progress_bar.progress(40)
            
            # 결과 표시
            st.markdown("---")
            st.subheader("📊 분석 결과")
            
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("발견된 출처", f"{len(citations)}개")
            with col2:
                st.metric("파일 형식", file_ext.upper())
            with col3:
                st.metric("파일 크기", f"{uploaded_file.size / 1024:.1f} KB")
            
            # 출처 목록 미리보기
            with st.expander("🔍 발견된 출처 목록 (처음 10개)", expanded=False):
                for i, citation in enumerate(citations[:10], 1):
                    st.markdown(f"**{i}.** 줄 {citation.line_number}: `{citation.citation_text}`")
                    st.caption(f"문맥: ...{citation.context_before} **{citation.citation_text}** {citation.context_after}...")
                if len(citations) > 10:
                    st.info(f"외 {len(citations) - 10}개의 출처가 더 있습니다.")
            
            # 파일 생성
            status_text.text("📝 엑셀 파일 생성 중...")
            progress_bar.progress(60)
            
            # 엑셀 파일 생성
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_excel:
                excel_path = tmp_excel.name
                exporter = ExcelExporter()
                exporter.export_citations(citations, excel_path)
            
            status_text.text("🎨 하이라이트 파일 생성 중...")
            progress_bar.progress(80)
            
            # 하이라이트 파일 생성
            with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp_highlight:
                highlight_path = tmp_highlight.name
                extractor.highlight_citations_in_docx(tmp_file_path, highlight_path)
                highlight_filename = f"{Path(uploaded_file.name).stem}_하이라이트.docx"
            
            progress_bar.progress(100)
            status_text.text("✅ 모든 작업이 완료되었습니다!")
            
            # 결과 파일 다운로드
            st.markdown("---")
            st.subheader("📥 결과 파일 다운로드")
            
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("### 📊 엑셀 파일")
                with open(excel_path, 'rb') as f:
                    excel_data = f.read()
                st.download_button(
                    label="📥 엑셀 파일 다운로드",
                    data=excel_data,
                    file_name=f"{Path(uploaded_file.name).stem}_출처분석.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
                st.caption(f"총 {len(citations)}개의 출처 정보가 포함되어 있습니다.")
            
            with col2:
                st.markdown("### 🎨 하이라이트 파일")
                with open(highlight_path, 'rb') as f:
                    highlight_data = f.read()
                
                mime_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                st.download_button(
                    label="📥 하이라이트 파일 다운로드",
                    data=highlight_data,
                    file_name=highlight_filename,
                    mime=mime_type,
                    use_container_width=True
                )
                st.caption("출처가 노란색으로 하이라이트되어 있습니다.")
            
            # 정리 (파일 다운로드 후에 삭제하도록 지연)
            # 다운로드가 완료될 때까지 파일을 유지하기 위해 삭제하지 않음
            # Streamlit이 세션이 끝나면 자동으로 정리됨
            
            st.success("🎉 분석이 완료되었습니다! 위의 버튼을 클릭하여 파일을 다운로드하세요.")
    
    except Exception as e:
        st.error(f"❌ 오류 발생: {str(e)}")
        import traceback
        with st.expander("오류 상세 정보"):
            st.code(traceback.format_exc())
        
        # 임시 파일 정리 (안전하게)
        if 'tmp_file_path' in locals():
            safe_delete_file(tmp_file_path)
        if 'excel_path' in locals():
            safe_delete_file(excel_path)
        if 'highlight_path' in locals():
            safe_delete_file(highlight_path)

else:
    # 업로드 전 안내
    st.info("👆 위의 파일 업로드 영역에 Word 파일을 드래그 앤 드롭하거나 클릭하여 선택하세요.")
    
    # 예시 이미지나 설명
    st.markdown("---")
    col1, col2, col3 = st.columns(3)
    
    with col1:
        st.markdown("""
        ### 1️⃣ 파일 업로드
        Word 파일을 선택하세요
        """)
    
    with col2:
        st.markdown("""
        ### 2️⃣ 자동 분석
        출처를 자동으로 찾고 분석합니다
        """)
    
    with col3:
        st.markdown("""
        ### 3️⃣ 결과 다운로드
        엑셀 파일과 하이라이트 파일을 받으세요
        """)

# 푸터
st.markdown("---")
st.markdown("""
<div style='text-align: center; color: gray;'>
    <p>논문 출처 분석 도구 | 자동 출처 탐지 및 하이라이트</p>
</div>
""", unsafe_allow_html=True)

