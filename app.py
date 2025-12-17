import streamlit as st
import pandas as pd
from docx import Document
from docx.document import Document as _Document
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from docx.table import _Cell, Table
from docx.text.paragraph import Paragraph
import os
import re
import io

# ==============================================================================
# 1. 핵심 함수 정의
# ==============================================================================
def iter_block_items(parent):
    """
    Word 문서의 문단(Paragraph)과 표(Table)를 작성된 순서대로 생성(Yield)합니다.
    """
    if isinstance(parent, _Document):
        parent_elm = parent.element.body
    elif isinstance(parent, _Cell):
        parent_elm = parent._tc
    else:
        raise ValueError("지원하지 않는 부모 객체입니다.")

    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)

def is_header_text(text):
    """
    텍스트가 제목(Header) 형식인지 판별하는 함수
    예: "1. 주제", "가. 내용", "● 참고" 등
    """
    header_pattern = re.compile(r"^(\d+[\.\)]|[IVX]+[\.\)]|[가-힣][\.\)]|[●■◆])\s+")
    return bool(header_pattern.match(text))

def parse_document_structure(doc_file):
    """
    문서를 읽어 { '제목(키)': '내용(값)' } 형태의 딕셔너리로 변환합니다.
    [업그레이드] 표 안에 숨어있는 제목까지 찾아냅니다.
    """
    doc = Document(doc_file)
    extracted_data = {}
    current_key = "도입부(제목 없음)" 
    current_content = []

    for block in iter_block_items(doc):
        # ----------------------------------------------------------------------
        # 1. 문단(Paragraph) 처리
        # ----------------------------------------------------------------------
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if not text:
                continue

            # 제목인지 확인 (정규식 또는 굵은 글씨)
            is_bold_title = (len(text) < 40 and block.runs and block.runs[0].bold)
            
            if is_header_text(text) or is_bold_title:
                # 기존 내용 저장
                if current_key and current_content:
                    extracted_data[current_key] = "\n".join(current_content).strip()
                
                # 새 제목 시작
                current_key = text
                current_content = [] 
            else:
                current_content.append(text)

        # ----------------------------------------------------------------------
        # 2. 표(Table) 처리 - [표 안의 셀도 제목인지 검사]
        # ----------------------------------------------------------------------
        elif isinstance(block, Table):
            # (1) 채점표/배점표 건너뛰기 로직
            full_table_text = ""
            for row in block.rows:
                for cell in row.cells:
                    full_table_text += cell.text
            
            if "채점" in full_table_text and ("배점" in full_table_text or "기준" in full_table_text):
                continue 

            # (2) 표 내부 순회
            for row in block.rows:
                # 행(Row) 단위로 데이터를 처리
                row_cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                
                if not row_cells:
                    continue
                
                # [중요] 셀 내용이 '제목' 패턴인지 확인합니다.
                # 보통 표 안의 제목은 첫 번째 셀에 위치합니다.
                first_cell_text = row_cells[0]
                
                # 첫 번째 셀이 "1. 주제" 처럼 제목 패턴이라면 키를 바꿉니다.
                if is_header_text(first_cell_text):
                    # 기존 내용 저장
                    if current_key and current_content:
                        extracted_data[current_key] = "\n".join(current_content).strip()
                    
                    current_key = first_cell_text
                    current_content = []
                    
                    # 제목 셀을 제외한 나머지 셀들을 내용으로 추가 (있다면)
                    if len(row_cells) > 1:
                        # 중복 제거 후 추가
                        unique_content = []
                        seen = set()
                        for c in row_cells[1:]:
                            if c not in seen:
                                unique_content.append(c)
                                seen.add(c)
                        if unique_content:
                            current_content.append(" | ".join(unique_content))
                
                else:
                    # 제목이 아니라면 그냥 내용으로 추가
                    # 중복 제거 로직
                    unique_cells = []
                    seen = set()
                    for cell_text in row_cells:
                        if cell_text not in seen:
                            unique_cells.append(cell_text)
                            seen.add(cell_text)
                    
                    if unique_cells:
                        current_content.append(" | ".join(unique_cells))

    # 마지막 항목 저장
    if current_key and current_content:
        extracted_data[current_key] = "\n".join(current_content).strip()

    # --------------------------------------------------------------------------
    # [불필요한 제목 제거 필터링]
    # --------------------------------------------------------------------------
    keys_to_delete = []
    ban_keywords = ["채점", "배점", "평가", "뒷면"]
    
    for k in extracted_data.keys():
        if any(word in k for word in ban_keywords):
            keys_to_delete.append(k)
        elif "기준" in k and ("●" in k or "표" in k):
            keys_to_delete.append(k)

    for k in set(keys_to_delete):
        del extracted_data[k]

    return extracted_data

# ==============================================================================
# 2. Streamlit UI 화면 구성
# ==============================================================================
st.set_page_config(page_title="만능 보고서 취합기", layout="wide")

if 'uploader_key' not in st.session_state:
    st.session_state['uploader_key'] = 0

def reset_app():
    st.session_state['uploader_key'] += 1

with st.sidebar:
    st.header("⚙️ 설정 및 도구")
    st.write("작업을 처음부터 다시 하려면 아래 버튼을 누르세요.")
    st.button("🔄 작업 초기화 (Reset)", on_click=reset_app, type="primary")

st.title("📂 만능 학생 보고서 취합기")
st.markdown("""
1. 학생들의 보고서 파일을 모두 업로드하세요.
2. 앱이 **첫 번째 파일**을 분석하여 추출할 수 있는 항목을 보여줍니다.
3. 원하는 항목을 선택하고 **[엑셀로 변환]** 버튼을 누르세요.
""")

st.divider()

uploaded_files = st.file_uploader(
    "보고서 파일들(.docx)을 드래그해서 넣으세요", 
    type=['docx'], 
    accept_multiple_files=True,
    key=f"uploader_{st.session_state['uploader_key']}" 
)

if not uploaded_files:
    st.info("👈 파일을 업로드하면 아래에 분석 결과가 나타납니다.")
else:
    st.success(f"총 {len(uploaded_files)}개의 파일이 인식되었습니다. 분석을 시작합니다!")
    
    first_file = uploaded_files[0]
    
    try:
        first_file.seek(0)
        structure_sample = parse_document_structure(first_file)
        detected_keys = list(structure_sample.keys())
        
        if not detected_keys:
            st.error("⚠️ 제목(Header)을 인식하지 못했습니다.")
        else:
            st.subheader("✅ 추출할 항목을 선택하세요")
            
            selected_keys = st.multiselect(
                "추출하고 싶은 주제(타이틀)를 고르세요:",
                options=detected_keys,
                default=detected_keys
            )
            
            with st.expander("🔍 첫 번째 파일 내용 미리보기 (클릭)"):
                preview_data = {k: structure_sample[k] for k in selected_keys if k in structure_sample}
                st.write(preview_data)

            st.write("") 

            if st.button("🚀 선택한 항목으로 엑셀 시트 생성하기", type="primary"):
                if not selected_keys:
                    st.warning("추출할 항목을 최소 하나 이상 선택해주세요.")
                else:  
                    all_data = []
                    progress_text = "파일을 분석하고 있습니다..."
                    my_bar = st.progress(0, text=progress_text)
                    
                    for i, file in enumerate(uploaded_files):
                        try:
                            file.seek(0)
                            file_data = parse_document_structure(file)
                            student_name = os.path.splitext(file.name)[0]
                            
                            row = {"학생명": student_name}
                            for key in selected_keys:
                                row[key] = file_data.get(key, "")
                            
                            all_data.append(row)
                        except Exception as e:
                            st.error(f"⚠️ '{file.name}' 처리 중 에러: {e}")
                        
                        my_bar.progress((i + 1) / len(uploaded_files), text=f"{i+1}/{len(uploaded_files)} 처리 중")
                    
                    my_bar.empty()
                    df_result = pd.DataFrame(all_data)
                    
                    st.success("🎉 취합이 완료되었습니다!")
                    st.dataframe(df_result.head())
                    
                    buffer = io.BytesIO()
                    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
                        df_result.to_excel(writer, index=False, sheet_name='Sheet1')
                        worksheet = writer.sheets['Sheet1']
                        worksheet.set_column(0, 0, 20)
                        worksheet.set_column(1, len(selected_keys), 40)
                        
                    st.download_button(
                        label="📥 엑셀 파일 다운로드",
                        data=buffer.getvalue(),
                        file_name="최종_보고서_취합결과.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

    except Exception as e:
        st.error(f"❌ 오류 발생: {e}")